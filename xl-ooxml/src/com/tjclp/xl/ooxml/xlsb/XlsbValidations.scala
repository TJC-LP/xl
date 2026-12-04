package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.*

/** Classic worksheet data validations (MS-XLSB §§2.4.55, 2.4.356). */
private[xl] object XlsbValidations:
  import XlsbRuleFields.*

  private val bounds = Map(
    1 -> DvBoundedType.Whole,
    2 -> DvBoundedType.Decimal,
    4 -> DvBoundedType.Date,
    5 -> DvBoundedType.Time,
    6 -> DvBoundedType.TextLength
  )
  private val boundsIds = bounds.iterator.map(_.swap).toMap
  private val operators = Vector(
    DvOperator.Between,
    DvOperator.NotBetween,
    DvOperator.Equal,
    DvOperator.NotEqual,
    DvOperator.GreaterThan,
    DvOperator.LessThan,
    DvOperator.GreaterThanOrEqual,
    DvOperator.LessThanOrEqual
  )
  private val errors = Vector(DvErrorStyle.Stop, DvErrorStyle.Warning, DvErrorStyle.Information)
  private val limits = Vector(32, 225, 32, 255)

  final case class Read(values: Vector[DataValidation], opaque: Vector[Array[Byte]])

  def read(path: String, bytes: Array[Byte], decode: Decode): XLResult[Vector[DataValidation]] =
    inspect(path, bytes, decode).map(_.values)

  def inspect(path: String, bytes: Array[Byte], decode: Decode): XLResult[Read] =
    final case class State(
      expected: Option[Int] = None,
      read: Read = Read(Vector.empty, Vector.empty)
    )
    Biff12
      .fold(path, bytes, 129, 130, State()) { (s, r) =>
        r.kind match
          case 573 =>
            r.int(14)
              .flatMap(count =>
                Either.cond(
                  count >= 0 && count <= 65534 && s.expected.isEmpty,
                  s.copy(expected = Some(count)),
                  r.invalid("invalid data validation count")
                )
              )
          case 64 if s.expected.isDefined =>
            readOne(r, decode).map {
              case Some(v) => s.copy(read = s.read.copy(values = s.read.values :+ v))
              case None =>
                s.copy(read =
                  s.read.copy(opaque =
                    s.read.opaque :+ java.util.Arrays.copyOfRange(bytes, r.frameOffset, r.endOffset)
                  )
                )
            }
          case 574 =>
            Either.cond(
              s.expected.contains(s.read.values.size + s.read.opaque.size),
              s.copy(expected = None),
              r.invalid("invalid data validation collection")
            )
          case 130 if s.expected.nonEmpty =>
            Left(r.invalid("unterminated data validation collection"))
          case _ => Right(s)
      }
      .map(_.read)

  private def readOne(r: Biff12.Record, decode: Decode): XLResult[Option[DataValidation]] =
    for
      flags <- r.int(0)
      (ranges, start) <- sqref(r, 4)
      base <- anchor(ranges)
      (after, msg) <- limits.foldM(start -> Vector.empty[Option[String]]) {
        case ((pos, refs), limit) =>
          nullable(r, pos, limit).map((v, end) => (end, refs :+ v))
      }
      (a, pos) <- formula(r, after)
      (b, end) <- formula(r, pos)
      _ <- Either.cond(end == r.payloadSize, (), r.invalid("trailing validation formula data"))
      typ = flags & 15
      usesSecond = typ != 0 && typ != 3 && typ != 7 && ((flags >>> 20) & 15) < 2
      // Some Excel conversions retain a numeric zero in the unused formula slot. Frame-check
      // both fields but project and evaluate only the bounds defined by the validation operator.
      f1 <- a.filter(_ => typ != 0).traverse(decode(_, base)).map(_.flatten)
      f2 <- b.filter(_ => usesSecond).traverse(decode(_, base)).map(_.flatten)
      severity <- errors
        .lift((flags >>> 4) & 7)
        .toRight(r.invalid("invalid validation error style"))
      kind <- typ match
        case 0 => Right(Some(DvKind.AnyValue))
        case 3 => Right(f1.map(DvKind.List.apply))
        case 7 => Right(f1.map(DvKind.Custom.apply))
        case t =>
          for
            typ <- bounds.get(t).toRight(r.invalid(s"unknown validation type $t"))
            op <- operators
              .lift((flags >>> 20) & 15)
              .toRight(r.invalid("invalid validation comparison"))
            _ <- Either.cond(
              a.nonEmpty && (!between(op) || b.nonEmpty),
              (),
              r.invalid("missing validation bound")
            )
          yield f1.filter(_ => !usesSecond || f2.nonEmpty).map(DvKind.Bounded(typ, op, _, f2))
    yield kind.filter(_ => ((flags >>> 10) & 255) == 0).map { k =>
      DataValidation.Rules(
        ranges,
        k,
        (flags & 256) != 0,
        (flags & 512) == 0,
        DvMessages(
          (flags & 0x40000) != 0,
          (flags & 0x80000) != 0,
          msg(2),
          msg(3),
          msg(0),
          msg(1),
          severity
        )
      )
    }

  def write(validations: Vector[DataValidation], encode: Encode): XLResult[Array[Byte]] =
    for
      _ <- Either.cond(
        validations.size <= 65534,
        (),
        XLError.InvalidWorkbook("too many data validations")
      )
      records <- validations.traverse {
        case d: DataValidation.Rules => writeOne(d, encode)
        case _: DataValidation.Preserved =>
          Left(XLError.InvalidWorkbook("cannot transcode opaque OOXML data validation"))
      }
    yield Biff12Out.encode { out =>
      if records.nonEmpty then
        out.record(
          573,
          Biff12Out.encode { p =>
            p.short(0)
            p.int(0)
            p.int(0)
            p.int(0)
            p.int(records.size)
          }
        )
        records.foreach(out.record(64, _))
        out.record(574)
    }

  private def between(op: DvOperator) = op == DvOperator.Between || op == DvOperator.NotBetween

  private def writeOne(d: DataValidation.Rules, encode: Encode): XLResult[Array[Byte]] =
    val (typ, op, f1, f2) = d.kind match
      case DvKind.AnyValue => (0, 0, None, None)
      case DvKind.List(f) => (3, 0, Some(f), None)
      case DvKind.Custom(f) => (7, 0, Some(f), None)
      case DvKind.Bounded(t, operator, a, b) =>
        (boundsIds(t), operators.indexOf(operator), Some(a), b)
    val msg = d.messages
    val texts = Vector(msg.errorTitle, msg.error, msg.promptTitle, msg.prompt)
    val flags =
      typ | (op << 20) | (errors.indexOf(msg.errorStyle) << 4) | (if d.allowBlank then 256 else 0) |
        (if !d.showDropdown then 512 else 0) | (if msg.showInputMessage then 0x40000 else 0) |
        (if msg.showErrorMessage then 0x80000
         else 0) | (if typ == 3 && f1.exists(_.startsWith("\"")) then 0x80 else 0)
    for
      base <- anchor(d.ranges)
      _ <- Either.cond(
        texts.zip(limits).forall((s, n) => s.forall(_.length <= n)),
        (),
        XLError.InvalidWorkbook("validation prompt or error message exceeds XLSB limits")
      )
      _ <- Either.cond(
        typ == 0 || typ == 3 || typ == 7 || f2.nonEmpty == (op < 2),
        (),
        XLError.InvalidWorkbook("incorrect validation bound count")
      )
      a <- f1.traverse(encode(_, base))
      b <- f2.traverse(encode(_, base))
    yield Biff12Out.encode { p =>
      p.int(flags)
      sqref(p, d.ranges)
      texts.foreach(nullable(p, _))
      a.fold(p.long(0))(p.bytes)
      b.fold(p.long(0))(p.bytes)
    }
