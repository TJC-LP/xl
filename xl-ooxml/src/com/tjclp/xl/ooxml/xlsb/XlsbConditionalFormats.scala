package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays

import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cf.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.styles.Dxf
import com.tjclp.xl.styles.color.Color

/**
 * Classic BIFF12 conditional formats (MS-XLSB §2.2.4). A block is typed only if all of its rules
 * and referenced DXFs project into XL. Otherwise it retains its complete source bytes.
 */
private[xl] object XlsbConditionalFormats:
  import XlsbRuleFields.*
  import XlsbStyleRecords.u16

  final case class Read(blocks: Vector[ConditionalFormat], opaque: Vector[Array[Byte]])
  private final case class Block(
    header: Biff12.Record,
    rules: Vector[Option[CfRule]],
    ranges: Vector[CellRange],
    priorityBase: ARef,
    pivot: Boolean,
    expected: Int,
    rule: Vector[Biff12.Record] = Vector.empty
  )

  private val operators = Vector(
    CfOperator.Between,
    CfOperator.NotBetween,
    CfOperator.Equal,
    CfOperator.NotEqual,
    CfOperator.GreaterThan,
    CfOperator.LessThan,
    CfOperator.GreaterThanOrEqual,
    CfOperator.LessThanOrEqual
  )
  private val texts =
    Vector(CfTextOp.Contains, CfTextOp.NotContains, CfTextOp.BeginsWith, CfTextOp.EndsWith)

  def read(
    path: String,
    bytes: Array[Byte],
    decode: Decode,
    dxfs: Vector[Option[Dxf]]
  ): XLResult[Read] =
    final case class State(block: Option[Block], result: Read)
    Biff12
      .fold(path, bytes, 129, 130, State(None, Read(Vector.empty, Vector.empty))) { (s, r) =>
        (s.block, r.kind) match
          case (None, 461) =>
            for
              count <- r.int(0)
              pivot <- r.int(4)
              (rs, _) <- sqref(r, 8)
              base <- anchor(rs)
            yield s.copy(block = Some(Block(r, Vector.empty, rs, base, pivot != 0, count)))
          case (Some(b), 463) if b.rule.isEmpty =>
            Right(s.copy(block = Some(b.copy(rule = Vector(r)))))
          case (Some(b), 464) if b.rule.nonEmpty =>
            decodeRule(b, decode, dxfs).map(rule =>
              s.copy(block = Some(b.copy(rules = b.rules :+ rule, rule = Vector.empty)))
            )
          case (Some(b), 462) if b.rule.isEmpty && b.rules.size == b.expected =>
            val result =
              if b.rules.forall(_.isDefined) then
                s.result.copy(blocks =
                  s.result.blocks :+ ConditionalFormat.Rules(b.ranges, b.rules.flatten, b.pivot)
                )
              else
                s.result.copy(opaque =
                  s.result.opaque :+ Arrays.copyOfRange(bytes, b.header.frameOffset, r.endOffset)
                )
            Right(State(None, result))
          case (_, 461 | 462 | 463 | 464) =>
            Left(r.invalid("inconsistent conditional format collection"))
          case (Some(b), 130) => Left(b.header.invalid("unterminated conditional format block"))
          case (Some(b), _) if b.rule.nonEmpty =>
            Right(s.copy(block = Some(b.copy(rule = b.rule :+ r))))
          case _ => Right(s)
      }
      .map(_.result)

  private def decodeRule(
    b: Block,
    decode: Decode,
    dxfs: Vector[Option[Dxf]]
  ): XLResult[Option[CfRule]] =
    val r = b.rule(0)
    for
      typ <- r.int(0)
      template <- r.int(4)
      dxfId <- r.int(8)
      priority <- r.int(12)
      parameter <- r.int(16)
      flags <- r.u16(28)
      (text, pos) <- nullable(r, 42, 32767)
      lengths <- Vector(30, 34, 38).traverse(r.int)
      formulas <- lengths.foldM(pos -> Vector.empty[Option[String]]) { case ((at, acc), n) =>
        if n == 0 then Right(at -> acc)
        else
          formula(r, at).flatMap((raw, end) =>
            raw.traverse(decode(_, b.priorityBase)).map(v => end -> (acc :+ v.flatten))
          )
      }
      dxf <-
        if dxfId == -1 then Right(None)
        else dxfs.lift(dxfId).toRight(r.invalid(s"invalid DXF index $dxfId"))
      stop = (flags & 2) != 0
      fs = formulas._2.flatten
      result <-
        if dxfId != -1 && dxf.isEmpty || fs.size != formulas._2.size then Right(None)
        else
          (typ, template) match
            case (1, 0) =>
              Right(for
                op <- operators.lift(parameter - 1)
                f1 <- fs.headOption
              yield CfRule.CellIs(op, f1, fs.lift(1), dxf, priority, stop))
            case (2, 1) => Right(fs.headOption.map(f => CfRule.Expression(f, dxf, priority, stop)))
            case (2, 8) =>
              Right(for
                op <- texts.lift(parameter)
                string <- text
              yield CfRule.Text(op, string, dxf, priority, stop))
            case (5, 5) =>
              Right(
                Some(
                  CfRule.Top10(parameter, (flags & 16) != 0, (flags & 8) != 0, dxf, priority, stop)
                )
              )
            case (6, 4) => XlsbIconSets.read(b.rule, b.priorityBase, priority, stop, decode)
            case (3, 2) | (4, 3) => visual(b, typ, priority, decode)
            case _ => Right(None)
    yield result

  private def visual(b: Block, typ: Int, priority: Int, decode: Decode): XLResult[Option[CfRule]] =
    for
      values <- b.rule.filter(_.kind == 471).traverse(readValue(_, b.priorityBase, decode))
      colors <- b.rule.filter(_.kind == 564).traverse(r => XlsbStyles.color(r, 0, Vector.empty))
      bars <- b.rule.find(_.kind == 467).traverse(r => r.byte(2))
    yield
      val vs = values.flatten
      val cs = colors.flatten
      if vs.size != values.size || cs.size != colors.size then None
      else if typ == 3 && vs.size == cs.size && (vs.size == 2 || vs.size == 3) then
        val points = vs.zip(cs).map(CfPoint.apply)
        Some(
          CfRule.ColorScale(
            points(0),
            Option.when(points.size == 3)(points(1)),
            points(points.size - 1),
            priority
          )
        )
      else if typ == 4 && vs.size == 2 && cs.size == 1 then
        bars.map(show => CfRule.DataBar(vs(0), vs(1), cs(0), show != 0, priority))
      else None

  private[xlsb] def readValue(r: Biff12.Record, at: ARef, decode: Decode): XLResult[Option[Cfvo]] =
    for
      kind <- r.int(0)
      n <- r.double(4)
      size <- r.int(20)
      result <-
        if size > 0 then
          formula(r, 24)
            .flatMap((f, _) => f.traverse(decode(_, at)).map(_.flatten.map(Cfvo.Formula.apply)))
        else
          kind match
            case 2 => Right(Some(Cfvo.Min))
            case 3 => Right(Some(Cfvo.Max))
            case 1 | 4 | 5 if n.isFinite =>
              val v = BigDecimal.decimal(n)
              Right(
                Some(
                  if kind == 1 then Cfvo.Num(v)
                  else if kind == 4 then Cfvo.Percent(v)
                  else Cfvo.Percentile(v)
                )
              )
            case _ => Right(None)
    yield result

  private final case class Header(
    typ: Int,
    template: Int,
    parameter: Int,
    priority: Int,
    dxf: Option[Dxf] = None,
    stop: Boolean = false,
    flags: Int = 0,
    text: Option[String] = None,
    formulas: Vector[String] = Vector.empty
  )

  def write(
    blocks: Vector[ConditionalFormat],
    encode: Encode,
    dxfIds: Map[Dxf, Int]
  ): XLResult[Array[Byte]] =
    blocks
      .traverse {
        case ConditionalFormat.Rules(rs, rules, pivot) =>
          for
            base <- anchor(rs)
            parts <- rules.traverse(rule => writeRule(rule, base, rs(0).start, encode, dxfIds))
            _ <- Either.cond(
              parts.nonEmpty,
              (),
              XLError.InvalidWorkbook("empty conditional format block")
            )
          yield Biff12Out.encode { out =>
            out.record(
              461,
              Biff12Out.encode { p =>
                p.int(parts.size)
                p.int(if pivot then 1 else 0)
                sqref(p, rs)
              }
            )
            parts.foreach(out.bytes)
            out.record(462)
          }
        case _: ConditionalFormat.Preserved =>
          Left(XLError.InvalidWorkbook("cannot transcode opaque OOXML conditional format"))
      }
      .map(parts => Biff12Out.encode(out => parts.foreach(out.bytes)))

  private def writeRule(
    rule: CfRule,
    base: ARef,
    first: ARef,
    encode: Encode,
    ids: Map[Dxf, Int]
  ): XLResult[Array[Byte]] =
    lazy val icon = rule match
      case p: CfRule.Preserved => XlsbIconSets.parse(p)
      case _ => Left(XLError.InvalidWorkbook("expected a preserved icon rule"))
    val header = rule match
      case CfRule.CellIs(op, f1, f2, d, priority, stop) =>
        val two = op == CfOperator.Between || op == CfOperator.NotBetween
        Either.cond(
          two == f2.isDefined,
          Header(
            1,
            0,
            operators.indexOf(op) + 1,
            priority,
            d,
            stop,
            formulas = Vector(f1) ++ f2.toList
          ),
          XLError.InvalidWorkbook("wrong number of conditional format bounds")
        )
      case CfRule.Expression(f, d, priority, stop) =>
        Right(Header(2, 1, 0, priority, d, stop, formulas = Vector(f)))
      case CfRule.Text(op, text, d, priority, stop) =>
        Right(
          Header(
            2,
            8,
            texts.indexOf(op),
            priority,
            d,
            stop,
            text = Some(text),
            formulas = Vector(CfTextOp.formula(op, text, first.toA1))
          )
        )
      case CfRule.Top10(rank, percent, bottom, d, priority, stop) =>
        Right(
          Header(
            5,
            5,
            rank,
            priority,
            d,
            stop,
            (if percent then 16 else 0) | (if bottom then 8 else 0)
          )
        )
      case CfRule.ColorScale(_, _, _, priority) => Right(Header(3, 2, 0, priority))
      case CfRule.DataBar(_, _, _, _, priority) => Right(Header(4, 3, 0, priority))
      case _: CfRule.Preserved =>
        icon.map(i => Header(6, 4, 0, i.priority, stop = i.stop))
    for
      h <- header
      _ <- Either.cond(
        h.priority > 0,
        (),
        XLError.InvalidWorkbook("conditional format priority must be positive")
      )
      dxf <- h.dxf.traverse(d =>
        ids.get(d).toRight(XLError.StyleError("missing differential style"))
      )
      fs <- h.formulas.traverse(encode(_, base))
      extras <- rule match
        case CfRule.ColorScale(lo, mid, hi, _) =>
          val points = Vector(lo) ++ mid.toList ++ Vector(hi)
          for
            vals <- points.traverse(p => value(p.cfvo, base, encode))
            _ <- points.traverse_(p => XlsbStyleWriter.validColor(Some(p.color)))
          yield Biff12Out.encode { p =>
            p.record(469)
            vals.foreach(p.record(471, _))
            points.foreach(v =>
              p.record(564, Biff12Out.encode(XlsbStyleWriter.color(_, Some(v.color))))
            )
            p.record(470)
          }
        case CfRule.DataBar(lo, hi, ink, show, _) =>
          for
            a <- value(lo, base, encode)
            b <- value(hi, base, encode)
            _ <- XlsbStyleWriter.validColor(Some(ink))
          yield Biff12Out.encode { p =>
            p.record(467, Array[Byte](10, 90, if show then 1 else 0))
            p.record(471, a)
            p.record(471, b)
            p.record(564, Biff12Out.encode(XlsbStyleWriter.color(_, Some(ink))))
            p.record(468)
          }
        case _: CfRule.Preserved => icon.flatMap(XlsbIconSets.records(_, base, encode))
        case _ => Right(Array.emptyByteArray)
    yield Biff12Out.encode { out =>
      out.record(
        463,
        Biff12Out.encode { p =>
          Vector(h.typ, h.template, dxf.getOrElse(-1), h.priority, h.parameter, 0, 0).foreach(p.int)
          p.short(h.flags | (if h.stop then 2 else 0))
          (0 until 3).foreach(i =>
            p.int(
              fs.lift(i)
                .fold(0)(b =>
                  java.nio.ByteBuffer.wrap(b).order(java.nio.ByteOrder.LITTLE_ENDIAN).getInt(0)
                )
            )
          )
          nullable(p, h.text)
          fs.foreach(p.bytes)
        }
      )
      out.bytes(extras)
      out.record(464)
    }

  private[xlsb] def value(v: Cfvo, at: ARef, encode: Encode): XLResult[Array[Byte]] =
    val (kind, num, f) = v match
      case Cfvo.Min => (2, BigDecimal(0), None)
      case Cfvo.Max => (3, BigDecimal(0), None)
      case Cfvo.Num(n) => (1, n, None)
      case Cfvo.Percent(n) => (4, n, None)
      case Cfvo.Percentile(n) => (5, n, None)
      case Cfvo.Formula(s) => (7, BigDecimal(0), Some(s))
    for
      _ <- Either.cond(
        num.toDouble.isFinite && ((kind != 4 && kind != 5) || (num >= 0 && num <= 100)),
        (),
        XLError.InvalidWorkbook("invalid conditional format threshold")
      )
      frame <- f.traverse(encode(_, at))
    yield Biff12Out.encode { p =>
      p.int(kind)
      p.double(num.toDouble)
      p.int(0)
      p.int(0)
      p.int(
        frame.fold(0)(b =>
          java.nio.ByteBuffer.wrap(b).order(java.nio.ByteOrder.LITTLE_ENDIAN).getInt(0)
        )
      )
      frame.foreach(p.bytes)
    }
