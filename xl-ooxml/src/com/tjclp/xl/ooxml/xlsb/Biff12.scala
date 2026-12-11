package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}

import scala.annotation.tailrec

import com.tjclp.xl.error.{XLError, XLResult}

/** Length-delimited records in an MS-XLSB binary part (§2.1.4). Offsets are part-relative. */
private[xl] object Biff12:
  /** Read a bounds-checked run of UTF-16 code units without replacing unpaired surrogates. */
  private[xlsb] def codeUnits(data: ByteBuffer, offset: Int, length: Int): String =
    data.slice(offset, length * 2).order(ByteOrder.LITTLE_ENDIAN).asCharBuffer().toString

  def cellMetadata(kind: Int): Boolean = kind == 49 || kind == 50
  def shortCell(kind: Int): Boolean = kind >= 12 && kind <= 18
  def cell(kind: Int): Boolean = (kind >= 1 && kind <= 18) || kind == 62

  final class Record(
    val kind: Int,
    path: String,
    val frameOffset: Int,
    data: ByteBuffer,
    val payloadOffset: Int,
    val payloadSize: Int,
    baseOffset: Long = 0L
  ):

    def location: String = s"$path byte ${baseOffset + frameOffset} (record $kind)"
    def endOffset: Int = payloadOffset + payloadSize
    def payloadBytes: Array[Byte] =
      java.util.Arrays.copyOfRange(data.array(), payloadOffset, endOffset)

    /**
     * Some producers omit the four-byte column of a contiguous scalar cell. Decode its fields
     * through the ordinary Cell layout; callers retain the physical record for splicing.
     */
    def explicitCell(column: Int): XLResult[Record] =
      if !shortCell(kind) then Right(this)
      else if column < 0 || column > com.tjclp.xl.addressing.Column.MaxIndex0 || payloadSize < 4
      then Left(invalid("invalid compact cell header or column"))
      else
        val expanded = ByteBuffer.allocate(payloadSize + 4).order(ByteOrder.LITTLE_ENDIAN)
        expanded.putInt(column)
        expanded.put(data.array(), payloadOffset, payloadSize)
        Right(
          new Record(kind - 11, path, 0, expanded, 0, expanded.capacity(), baseOffset + frameOffset)
        )

    def invalid(reason: String): XLError = XLError.ParseError(location, reason)

    private def field[A](offset: Int, width: Int)(read: Int => A): XLResult[A] =
      if offset >= 0 && offset <= payloadSize - width then Right(read(payloadOffset + offset))
      else Left(invalid(s"truncated field at payload byte $offset"))

    def int(offset: Int): XLResult[Int] = field(offset, 4)(data.getInt)
    def byte(offset: Int): XLResult[Int] = field(offset, 1)(i => data.get(i) & 0xff)
    def double(offset: Int): XLResult[Double] = field(offset, 8)(data.getDouble)

    /** XLWideString counts UTF-16 code units. Check before multiplying or allocating. */
    def string(offset: Int, limit: Int): XLResult[String] =
      int(offset).flatMap { length =>
        if length < 0 || length > (payloadSize - offset - 4) / 2 then
          Left(invalid(s"invalid UTF-16 length $length at payload byte $offset"))
        else if limit > 0 && length > limit then
          Left(XLError.SecurityError(s"$location string length $length exceeds $limit"))
        else
          // A charset decoder replaces malformed sequences and can consume two code units
          // for one replacement. Later fields start after the declared number of code units.
          Right(codeUnits(data, payloadOffset + offset + 4, length))
      }

  private final class Frames(path: String, bytes: Array[Byte]):
    def invalid(at: Int, reason: String) = XLError.ParseError(s"$path byte $at", reason)

    @tailrec
    def variable(at: Int, remaining: Int, shift: Int, acc: Int): XLResult[(Int, Int)] =
      if at >= bytes.length then Left(invalid(at, "truncated record header"))
      else
        val b = bytes(at) & 0xff
        val value = acc | ((b & 0x7f) << shift)
        if b < 128 then Right(value -> (at + 1))
        else if remaining == 1 then Left(invalid(at, "overlong record header"))
        else variable(at + 1, remaining - 1, shift + 7, value)

    /** The PivotCache definition and PivotTable view grammars allow an ACUID before their root. */
    def pivotRootOffset(begin: Int): XLResult[Int] = recordAt(0).flatMap { (first, next) =>
      if first.kind == begin then Right(0)
      else if first.kind == 37 then
        for
          selector <- readExtension(first)
          _ <- Either.cond(
            pivotRevisionSelector(selector),
            (),
            first.invalid("unsupported pivot root extension")
          )
          (uid, afterUid) <- recordAt(next)
          _ <- Either.cond(
            uid.kind == 3072 && uid.payloadSize == 16,
            (),
            uid.invalid("invalid pivot root revision UID")
          )
          (close, offset) <- recordAt(afterUid)
          _ <- Either.cond(
            close.kind == 38 && close.payloadSize == 0,
            (),
            close.invalid("invalid pivot root revision end")
          )
          (root, _) <- recordAt(offset)
          _ <- Either.cond(
            root.kind == begin,
            (),
            root.invalid(s"expected pivot root record $begin")
          )
        yield offset
      else Left(invalid(0, s"expected XLSB part starting with record $begin"))
    }

    val data = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)

    def recordAt(at: Int): XLResult[(Record, Int)] =
      for
        (kind, afterType) <- variable(at, 2, 0, 0)
        (length, payload) <- variable(afterType, 4, 0, 0)
        _ <- Either.cond(length <= bytes.length - payload, (), invalid(at, "truncated payload"))
      yield new Record(
        kind,
        path,
        at,
        data,
        payload,
        length
      ) -> (payload + length)

  /**
   * Visit physical records including extension envelopes. Used when retaining or inspecting their
   * exact byte ranges. Part grammar is validated by the semantic fold.
   */
  def foldFrames[A](path: String, bytes: Array[Byte], initial: A)(
    consume: (A, Record) => XLResult[A]
  ): XLResult[A] =
    val frames = new Frames(path, bytes)
    @tailrec
    def loop(at: Int, state: A): XLResult[A] =
      if at == bytes.length then Right(state)
      else
        frames.recordAt(at) match
          case Left(error) => Left(error)
          case Right((record, next)) =>
            consume(state, record) match
              case Left(error) => Left(error)
              case Right(updated) => loop(next, updated)
    loop(0, initial)

  final case class ProductVersion(product: Int, version: Int, laterVersions: Boolean)
  final case class Extension(kind: Int, offset: Int, targets: Vector[ProductVersion]):
    def includesExcel: Boolean = targets.exists(_.product == 0)

    def description: String =
      targets.map(t => s"product ${t.product} version ${t.version}").mkString(", ")

  /**
   * FRT and AC record identifiers are local to a producer. An unspecified selector leaves the
   * envelope opaque; the regular BIFF frame bounds and matching end records still apply.
   */
  def readExtension(r: Record): XLResult[Extension] =
    def target(offset: Int): XLResult[ProductVersion] = r.int(offset).map { field =>
      ProductVersion((field >>> 16) & 0x7fff, field & 0xffff, r.kind == 35 || field < 0)
    }
    val targets = r.kind match
      case 35 if r.payloadSize == 4 => target(0).map(Vector(_))
      case 37 if r.payloadSize >= 2 =>
        for
          low <- r.byte(0)
          high <- r.byte(1)
          count = low | (high << 8)
          values <-
            if r.payloadSize == 2 + count * 4 then
              (0 until count).foldLeft[XLResult[Vector[ProductVersion]]](Right(Vector.empty)) {
                (acc, i) =>
                  acc.flatMap(items => target(2 + 4 * i).map(items :+ _))
              }
            else Right(Vector.empty)
        yield values
      case _ => Right(Vector.empty)
    targets.map(Extension(r.kind, r.frameOffset, _))

  private[xlsb] def pivotRevisionSelector(ext: Extension): Boolean =
    ext.kind == 37 && ext.targets == Vector(ProductVersion(0, 0x1000, true))

  def excelBlock(blocks: List[Extension], kind: Int): Boolean = blocks match
    case b :: Nil => b.kind == kind && b.includesExcel
    case _ => false

  /**
   * Visit extension payloads with their actual enclosing block identities. BIFF12 explicitly
   * permits codes in a future-record block to coincide with ordinary cell records.
   */
  def foldWithContext[A](path: String, bytes: Array[Byte], initial: A)(
    f: (A, Record, List[Extension]) => XLResult[A]
  ): XLResult[A] =
    foldFrames(path, bytes, (initial, List.empty[Extension])) { case ((state, blocks), r) =>
      r.kind match
        case 35 | 37 => readExtension(r).map(b => state -> (b :: blocks))
        case 36 | 38 =>
          blocks match
            case start :: rest if start.kind + 1 == r.kind => Right(state -> rest)
            case _ => Left(r.invalid("unexpected extension end"))
        case _ => f(state, r, blocks).map(_ -> blocks)
    }.flatMap { (state, blocks) =>
      Either.cond(blocks.isEmpty, state, XLError.ParseError(path, "unterminated extension block"))
    }

  /** Fold one framed part, skipping uninterpreted payloads without copying them. */
  def fold[A](path: String, bytes: Array[Byte], begin: Int, end: Int, initial: A)(
    consume: (A, Record) => XLResult[A]
  ): XLResult[A] =
    val frames = new Frames(path, bytes)
    import frames.{recordAt, invalid}

    def from(start: Int): XLResult[A] =
      @tailrec
      def loop(at: Int, state: A, extensionEnds: List[Int]): XLResult[A] =
        if at == bytes.length then Left(invalid(at, s"missing end record $end"))
        else
          recordAt(at) match
            case Left(err) => Left(err)
            case Right((r, _)) if at == start && r.kind != begin =>
              Left(invalid(at, s"expected XLSB part starting with record $begin"))
            // Future and alternate-content records belong to their extension, even when their
            // numeric types coincide with ordinary cells. Both kinds of block can nest (§2.1.6).
            case Right((r, next)) if r.kind == 35 || r.kind == 37 =>
              loop(next, state, (r.kind + 1) :: extensionEnds)
            case Right((r, next)) if r.kind == 36 || r.kind == 38 =>
              extensionEnds match
                case expected :: rest if r.kind == expected => loop(next, state, rest)
                case _ => Left(invalid(at, "unexpected extension end record"))
            case Right((_, next)) if extensionEnds.nonEmpty => loop(next, state, extensionEnds)
            case Right((r, next)) if r.kind == end =>
              if next == bytes.length then consume(state, r)
              else Left(invalid(at, "data after end record"))
            case Right((r, _)) if at != start && r.kind == begin =>
              Left(invalid(at, s"duplicate start record $begin"))
            case Right((r, next)) =>
              consume(state, r) match
                case Left(err) => Left(err)
                case Right(updated) => loop(next, updated, Nil)
      loop(start, initial, Nil)

    if begin == 179 || begin == 280 then frames.pivotRootOffset(begin).flatMap(from)
    else from(0)
