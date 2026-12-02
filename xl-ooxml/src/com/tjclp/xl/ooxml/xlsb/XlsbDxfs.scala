package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.styles.{Dxf, DxfFont}
import com.tjclp.xl.styles.border.{Border, BorderSide}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.{Fill, PatternType}
import com.tjclp.xl.styles.numfmt.NumFmt

/** BIFF12 differential styles. None represents an opaque DXF at its original index. */
private[xl] object XlsbDxfs:
  import XlsbStyleRecords.*
  private final case class Parts(
    dxf: Dxf = Dxf(),
    pattern: Option[PatternType] = None,
    fg: Option[Color] = None,
    bg: Option[Color] = None,
    code: Option[String] = None,
    formatId: Option[Int] = None,
    opaque: Boolean = false
  )

  def read(path: String, bytes: Array[Byte]): XLResult[Vector[Option[Dxf]]] =
    Biff12
      .fold(path, bytes, 278, 279, (false, Vector.empty[Option[Dxf]])) { case ((active, dxfs), r) =>
        r.kind match
          case 505 => Right(true -> dxfs)
          case 506 => Right(false -> dxfs)
          case 507 if active => readOne(r).map(d => active -> (dxfs :+ d))
          case _ => Right(active -> dxfs)
      }
      .map(_._2)

  private def readOne(r: Biff12.Record): XLResult[Option[Dxf]] =
    for
      count <- r.u16(4)
      _ <- Either.cond(
        count <= (r.payloadSize - 6) / 4,
        (),
        r.invalid("invalid DXF property count")
      )
      pair <- (0 until count).toVector.foldM(6 -> Parts()) { case ((pos, s), _) =>
        for
          typ <- r.u16(pos)
          size <- r.u16(pos + 2)
          _ <- Either.cond(
            size >= 4 && size <= r.payloadSize - pos,
            (),
            r.invalid("invalid DXF property length")
          )
          next <- readProperty(r, pos + 4, typ, size - 4, s)
        yield (pos + size, next)
      }
      (end, s) = pair
      _ <- Either.cond(end == r.payloadSize, (), r.invalid("trailing DXF bytes"))
    yield
      val fill = s.pattern match
        case Some(PatternType.None) => Some(Fill.None)
        case Some(PatternType.Solid) | None => s.fg.orElse(s.bg).map(Fill.Solid.apply)
        case Some(p) => Some(Fill.Pattern(s.fg, s.bg, p))
      val format =
        s.code.map(NumFmt.Custom.apply).orElse(s.formatId.flatMap(id => NumFmt.fromId(id)))
      Option.when(!s.opaque && (s.formatId.isEmpty || format.nonEmpty))(
        s.dxf.copy(fill = fill, numFmt = format)
      )

  private def readProperty(
    r: Biff12.Record,
    at: Int,
    typ: Int,
    size: Int,
    s: Parts
  ): XLResult[Parts] =
    def font(f: DxfFont => DxfFont) =
      s.copy(dxf = s.dxf.copy(font = Some(f(s.dxf.font.getOrElse(DxfFont())))))
    def exact(n: Int) = Either.cond(size == n, (), r.invalid(s"invalid size for DXF property $typ"))
    def c = XlsbStyles.color(r, at, Vector.empty)
    typ match
      case 0 =>
        for
          _ <- exact(1)
          id <- r.byte(at)
          pattern <- patterns.lift(id).toRight(r.invalid("invalid DXF fill pattern"))
        yield s.copy(pattern = Some(pattern))
      case 1 | 2 | 5 =>
        exact(8).flatMap(_ =>
          c.map(v =>
            typ match
              case 1 => s.copy(fg = v)
              case 2 => s.copy(bg = v)
              case _ => font(_.copy(color = v))
          )
        )
      case id if id >= 6 && id <= 10 =>
        for
          _ <- exact(10)
          value <- c
          line <- r.u16(at + 8)
          style <- lines.lift(line).toRight(r.invalid("invalid DXF border style"))
        yield
          val side = BorderSide(style, value)
          val b = s.dxf.border.getOrElse(Border.none)
          val border = id match
            case 6 => b.withTop(side)
            case 7 => b.withBottom(side)
            case 8 => b.withLeft(side)
            case 9 => b.withRight(side)
            case _ => b.withDiagonal(b.diagonal.copy(side = side))
          s.copy(dxf = s.dxf.copy(border = Some(border)))
      case 13 | 14 =>
        exact(1).flatMap(_ =>
          r.byte(at).flatMap {
            case 0 => Right(s.copy(opaque = true))
            case 1 =>
              val b = s.dxf.border.getOrElse(Border.none)
              val diag =
                if typ == 13 then b.diagonal.copy(up = true) else b.diagonal.copy(down = true)
              Right(s.copy(dxf = s.dxf.copy(border = Some(b.withDiagonal(diag)))))
            case v => Left(r.invalid(s"invalid differential diagonal flag $v"))
          }
        )
      case 25 => exact(2).flatMap(_ => r.u16(at).map(v => font(_.copy(bold = Some(v >= 700)))))
      case 26 =>
        for
          _ <- exact(2)
          id <- r.u16(at)
          u <- underlines.get(id).toRight(r.invalid("invalid DXF underline"))
        yield font(_.copy(underline = Some(u)))
      case 28 | 29 =>
        exact(1).flatMap(_ =>
          r.byte(at)
            .map(v =>
              if typ == 28 then font(_.copy(italic = Some(v != 0)))
              else font(_.copy(strike = Some(v != 0)))
            )
        )
      case 38 =>
        for
          n <- r.u16(at)
          _ <- exact(2 + n * 2)
        yield s.copy(code =
          Some(new String(r.payloadBytes, at + 2, n * 2, StandardCharsets.UTF_16LE))
        )
      case 41 => exact(2).flatMap(_ => r.u16(at).map(v => s.copy(formatId = Some(v))))
      case _ => Right(s.copy(opaque = true))

  private[xlsb] def write(d: Dxf): XLResult[Array[Byte]] =
    val properties = Vector.newBuilder[(Int, Array[Byte])]
    def prop(id: Int)(write: Biff12Out => Unit): Unit = {
      properties += id -> Biff12Out.encode(write); ()
    }
    def color(id: Int, c: Option[Color]): Unit = prop(id)(XlsbStyleWriter.color(_, c))
    val border =
      d.border.toList.flatMap(b => Vector(b.top, b.bottom, b.left, b.right, b.diagonal.side))
    val fillColors = d.fill.toList.flatMap {
      case Fill.None => Vector.empty
      case Fill.Solid(ink) => Vector(ink)
      case Fill.Pattern(fg, bg, _) => fg.toList ++ bg.toList
    }
    val colors = d.font.flatMap(_.color).toList ++ fillColors ++ border.flatMap(_.color)
    for
      _ <- colors.traverse_(v => XlsbStyleWriter.validColor(Some(v)))
      _ <- Either.cond(
        d.numFmt.forall(f => NumFmt.formatCode(f).length <= 255),
        (),
        XLError.StyleError("DXF number format exceeds XLSB limits")
      )
    yield
      d.fill.foreach {
        case Fill.None => prop(0)(_.byte(0))
        case Fill.Solid(c) => color(2, Some(c))
        case Fill.Pattern(fg, bg, pattern) =>
          prop(0)(_.byte(patterns.indexOf(pattern)))
          fg.foreach(c => color(1, Some(c)))
          bg.foreach(c => color(2, Some(c)))
      }
      d.font.foreach { f =>
        f.color.foreach(v => color(5, Some(v)))
        f.bold.foreach(v => prop(25)(_.short(if v then 700 else 400)))
        f.italic.foreach(v => prop(28)(_.byte(if v then 1 else 0)))
        f.strike.foreach(v => prop(29)(_.byte(if v then 1 else 0)))
        f.underline.foreach(v => prop(26)(_.short(underlines.iterator.map(_.swap).toMap.apply(v))))
      }
      border.zipWithIndex.filterNot(_._1 == BorderSide.none).foreach { (s, i) =>
        prop(6 + i) { p =>
          XlsbStyleWriter.color(p, s.color)
          p.short(lines.indexOf(s.style))
        }
      }
      d.border.foreach { b =>
        if b.diagonal.up then prop(13)(_.byte(1))
        if b.diagonal.down then prop(14)(_.byte(1))
      }
      d.numFmt.foreach { fmt =>
        NumFmt.builtInId(fmt) match
          case Some(id) => prop(41)(_.short(id))
          case None =>
            prop(38) { p =>
              val code = NumFmt.formatCode(fmt)
              p.short(code.length)
              code.foreach(c => p.short(c.toInt))
            }
      }
      val props = properties.result().sortBy(_._1)
      Biff12Out.encode { p =>
        p.int(0)
        p.short(props.size)
        props.foreach { (id, b) =>
          p.short(id)
          p.short(b.length + 4)
          p.bytes(b)
        }
      }
