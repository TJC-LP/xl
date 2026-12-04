package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.style.{ColorHelpers, OoxmlStyles, StyleIndex}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.border.{Border, BorderSide}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt

private[xlsb] object XlsbStyleWriter:
  import XlsbStyleRecords.*

  private def valid(condition: Boolean, reason: => String): XLResult[Unit] =
    Either.cond(condition, (), XLError.StyleError(reason))

  def write(
    index: StyleIndex,
    dxfs: Vector[com.tjclp.xl.styles.Dxf],
    allowUnmodeledXml: Boolean = false
  ): XLResult[Array[Byte]] =
    val fonts = if index.fonts.isEmpty then Vector(Font.default) else index.fonts
    val fills = (Vector(Fill.None, OoxmlStyles.defaultGray125) ++ index.fills).distinct
    val borders = (Vector(Border.none) ++ index.borders).distinct
    val fmtByCode = index.numFmts.iterator.map(_.swap).toMap
    val components = Components(
      fonts.zipWithIndex.toMap,
      fills.zipWithIndex.toMap,
      borders.zipWithIndex.toMap,
      fmtByCode,
      index.numFmts.iterator.map(_._1).toSet
    )
    for
      _ <- valid(
        fonts.size <= 65491 && fills.size <= 65431 && borders.size <= 65430,
        "style component table exceeds XLSB limits"
      )
      _ <- valid(
        index.cellStyles.nonEmpty && index.cellStyles.size <= 65430,
        "XLSB requires 1–65430 cell XFs"
      )
      _ <- valid(
        index.xfIds.forall(_ == 0),
        "fresh XLSB styles require named style master definitions for nonzero xfIds"
      )
      _ <- valid(
        index.numFmts.distinctBy(_._1).size == index.numFmts.size,
        "duplicate number format ID"
      )
      dxfRecords <- dxfs.traverse(XlsbDxfs.write)
      fmts <- index.numFmts.traverse((id, fmt) => formatRecord(id, fmt))
      fontRecords <- fonts.traverse(fontRecord)
      fillRecords <- fills.traverse(fillRecord)
      borderRecords <- borders.traverse(borderRecord(_, allowUnmodeledXml))
      xfs <- index.cellStyles.traverse(xfRecord(_, components))
    yield Biff12Out.encode { out =>
      out.record(278)
      if fmts.nonEmpty then section(out, Formats, 44, fmts)
      section(out, Fonts, 43, fontRecords)
      section(out, Fills, 45, fillRecords)
      section(out, Borders, 46, borderRecords)
      section(out, StyleXfs, 47, Vector(xf(0xffff, 0, 0, 0, 0, CellStyle.default, 0)))
      section(out, CellXfs, 47, xfs)
      val normal = Biff12Out.encode { p =>
        p.int(0) // ixfe, the Normal master
        p.short(1) // fBuiltIn
        p.byte(0) // builtin id of Normal
        p.byte(0xff) // iLevel, unused outside outline styles
        p.wideString("Normal")
      }
      section(out, 619, 48, Vector(normal))
      section(out, 505, 507, dxfRecords) // BrtBeginDXFs
      out.record(
        508,
        Biff12Out.encode { p =>
          p.int(0)
          p.int(-1) // null default table and pivot style names
          p.int(-1)
        }
      )
      out.record(509)
      out.record(279)
    }

  private[xlsb] def section(
    out: Biff12Out,
    begin: Int,
    item: Int,
    payloads: Vector[Array[Byte]]
  ): Unit =
    out.record(begin, Biff12Out.encode(_.int(payloads.size)))
    payloads.foreach(out.record(item, _))
    out.record(begin + 1)

  /** MS-XLSB §2.4.688 permits overrides for these reserved number-format slots. */
  private[xlsb] def permitsBuiltInDeclaration(id: Int): Boolean =
    (5 to 8).contains(id) || (23 to 26).contains(id) || (41 to 44).contains(id) || (63 to 66)
      .contains(id)

  /**
   * A cross-format source may have an XML declaration in a reserved slot BIFF12 cannot write. Give
   * its code a legal custom slot; XlsbNamedStyles reports this identity change to the policy.
   */
  def conversionIndex(index: StyleIndex): XLResult[StyleIndex] =
    val (unsupported, kept) = index.numFmts.partition((id, _) =>
      id < NumFmt.FirstCustomId && !permitsBuiltInDeclaration(id)
    )
    if unsupported.isEmpty then Right(index)
    else
      val used = scala.collection.mutable.Set.from(kept.map(_._1))
      val ids = scala.collection.mutable.Map.from(kept.collect {
        case (i, f) if i >= NumFmt.FirstCustomId => f -> i
      })
      val extra = Vector.newBuilder[(Int, NumFmt)]
      unsupported
        .traverse { (old, fmt) =>
          ids
            .get(fmt)
            .orElse((NumFmt.FirstCustomId to 382).find(i => !used(i)))
            .toRight(XLError.StyleError("too many XLSB custom number formats"))
            .map { id =>
              if !used(id) then { used += id; ids.update(fmt, id); extra += id -> fmt }
              old -> id
            }
        }
        .map { pairs =>
          val remap = pairs.toMap
          index.copy(
            numFmts = kept ++ extra.result(),
            cellStyles = index.cellStyles
              .map(s => s.numFmtId.flatMap(remap.get).fold(s)(i => s.copy(numFmtId = Some(i))))
          )
        }

  private[xlsb] def formatRecord(id: Int, fmt: NumFmt): XLResult[Array[Byte]] =
    val code = NumFmt.formatCode(fmt)
    val legal = permitsBuiltInDeclaration(id) || (164 to 382).contains(id)
    valid(
      legal && code.nonEmpty && code.length <= 255,
      s"number format $id exceeds XLSB format ID or code limits"
    ).map { _ =>
      Biff12Out.encode { p =>
        p.short(id)
        p.wideString(code)
      }
    }

  private[xlsb] def validColor(c: Option[Color]): XLResult[Unit] = c match
    case Some(Color.Theme(_, tint)) => valid(tint >= -1 && tint <= 1, s"invalid theme tint $tint")
    case _ => Right(())

  private[xlsb] def color(p: Biff12Out, value: Option[Color]): Unit = value match
    case None => p.long(0)
    case Some(Color.Rgb(argb)) =>
      p.byte(5)
      p.byte(0)
      p.short(0)
      p.byte(argb >>> 16)
      p.byte(argb >>> 8)
      p.byte(argb)
      p.byte(argb >>> 24)
    case Some(Color.Theme(slot, tint)) =>
      p.byte(6) // cache is absent, resolve index against the workbook theme
      p.byte(ColorHelpers.themeSlotToIndex(slot))
      p.short(math.round(tint * (if tint < 0 then 32768 else 32767)).toInt)
      p.int(0)

  private[xlsb] def fontRecord(font: Font): XLResult[Array[Byte]] =
    val twips = math.round(font.sizePt * 20.0)
    for
      _ <- valid(
        twips >= 20 && twips <= 8191 && twips / 20.0 == font.sizePt,
        s"font size ${font.sizePt} cannot be represented in XLSB twips"
      )
      _ <- valid(
        font.name.nonEmpty && font.name.length <= 31,
        s"invalid XLSB font name ${font.name}"
      )
      _ <- validColor(font.color)
    yield Biff12Out.encode { p =>
      p.short(twips.toInt)
      p.short(
        (if font.bold then 1 else 0) | (if font.italic then 2 else 0) | (if font.strike then 8
                                                                         else 0)
      )
      p.short(if font.bold then 700 else 400)
      p.short(scripts.indexOf(font.script)) // BrtFont.sss
      p.byte(underlineIds(font.underline))
      p.byte(0) // family, character set, reserved
      p.short(0)
      color(p, font.color)
      p.byte(0) // explicit font name
      p.wideString(font.name)
    }

  private val underlineIds = underlines.iterator.map(_.swap).toMap

  private[xlsb] def fillRecord(fill: Fill): XLResult[Array[Byte]] =
    val (id, fg, bg) = fill match
      case Fill.None => (0, None, None)
      case Fill.Solid(c) => (1, Some(c), None)
      case Fill.Pattern(fg, bg, pattern) => (patterns.indexOf(pattern), fg, bg)
    (validColor(fg), validColor(bg)).mapN { (_, _) =>
      Biff12Out.encode { p =>
        p.int(id)
        color(p, fg)
        color(p, bg)
        p.bytes(new Array[Byte](48)) // required, ignored gradient parameters of a pattern fill
      }
    }

  private[xlsb] def borderRecord(
    border: Border,
    allowUnmodeledXml: Boolean = false
  ): XLResult[Array[Byte]] =
    if border.sourceXml.nonEmpty then
      XlsbStyleBinary
        .encode(
          "source border",
          XlsbStyleXml.borders,
          com.tjclp.xl.ooxml.style.BorderXml.write(border)
        )
        .flatMap { (bytes, losses) =>
          losses.headOption
            .filterNot(_ => allowUnmodeledXml)
            .fold[XLResult[Array[Byte]]](Right(bytes))(why =>
              Left(XLError.UnsupportedCapability("encode XLSB border", "source border", why))
            )
        }
    else
      val sides = Vector(border.top, border.bottom, border.left, border.right, border.diagonal.side)
      sides
        .traverse_(s => validColor(s.color))
        .map(_ =>
          Biff12Out.encode { p =>
            p.byte((if border.diagonal.down then 1 else 0) | (if border.diagonal.up then 2 else 0))
            sides.foreach(s => { p.byte(lines.indexOf(s.style)); p.byte(0); color(p, s.color) })
          }
        )

  private[xlsb] final case class Components(
    fontIds: Map[Font, Int],
    fillIds: Map[Fill, Int],
    borderIds: Map[Border, Int],
    formatIds: Map[NumFmt, Int],
    declaredIds: Set[Int]
  )

  private[xlsb] def xfRecord(style: CellStyle, components: Components): XLResult[Array[Byte]] =
    for
      font <- components.fontIds
        .get(style.font)
        .orElse(Option.when(style.font == Font.default)(0))
        .toRight(XLError.StyleError("font missing from style table"))
      fill <- components.fillIds
        .get(style.fill)
        .toRight(XLError.StyleError("fill missing from style table"))
      border <- components.borderIds
        .get(style.border)
        .toRight(XLError.StyleError("border missing from style table"))
      format <- style.numFmtId
        .filter(i => (i >= 0 && i < NumFmt.FirstCustomId) || components.declaredIds(i))
        .orElse(components.formatIds.get(style.numFmt))
        .orElse(NumFmt.builtInId(style.numFmt))
        .toRight(XLError.StyleError("number format missing from style table"))
      _ <- valid(style.align.indent <= 250, "XLSB indentation exceeds 250")
    yield
      val overrides = (if format != 0 then 1 else 0) | (if font != 0 then 2 else 0) |
        (if style.align != CellStyle.default.align then 4 else 0) | (if border != 0 then 8 else 0) |
        (if fill != 0 then 16 else 0) | (if style.protection.isDefined then 32 else 0)
      xf(0, format, font, fill, border, style, overrides)

  private def xf(
    parent: Int,
    format: Int,
    font: Int,
    fill: Int,
    border: Int,
    style: CellStyle,
    overrides: Int
  ): Array[Byte] =
    Biff12Out.encode { p =>
      p.short(parent)
      p.short(format)
      p.short(font)
      p.short(fill)
      p.short(border)
      p.byte(style.align.textRotation)
      p.byte(style.align.indent)
      p.byte(
        horizontals.indexOf(style.align.horizontal) | (verticals.indexOf(
          style.align.vertical
        ) << 3) | (if style.align.wrapText then 64 else 0)
      )
      val lock = style.effectiveProtection
      p.byte((if lock.locked then 16 else 0) | (if lock.hidden then 32 else 0))
      p.short(overrides)
    }
