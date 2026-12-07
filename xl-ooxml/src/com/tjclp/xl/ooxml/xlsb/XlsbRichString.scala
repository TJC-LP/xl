package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.styles.font.Font

/**
 * RichStr (MS-XLSB §2.5.122), common to BrtSSTItem and BrtCellRString. Run indices count UTF-16
 * code units. An initial range before the first run inherits the cell's font.
 */
private[xl] object XlsbRichString:
  import XlsbStyleRecords.u16

  final case class PhoneticRun(start: Int, baseStart: Int, baseLength: Int, fontId: Int, flags: Int)
  final case class Phonetics(
    text: String,
    runs: Vector[PhoneticRun],
    sharedFormat: Option[(Int, Int)] = None
  )
  final case class Decoded(value: CellValue, phonetics: Option[Phonetics])

  private val max = 32767

  def read(r: Biff12.Record, offset: Int, fonts: Vector[Font], limit: Int): XLResult[Decoded] =
    read(r, offset, fonts, limit, Vector.empty)
  def read(
    r: Biff12.Record,
    offset: Int,
    fonts: Vector[Font],
    limit: Int,
    properties: Vector[Option[String]]
  ): XLResult[Decoded] =
    val bound = if limit <= 0 then max else math.min(limit, max)
    for
      flags <- r.byte(offset)
      text <- r.string(offset + 1, bound)
      first = offset + 5 + 2 * text.length
      count <- if (flags & 1) != 0 then r.int(first) else Right(0)
      _ <- Either.cond(
        count >= 0 && count <= math.min(max, text.length + 1),
        (),
        r.invalid(s"invalid rich run count $count")
      )
      start = if (flags & 1) != 0 then first + 4 else first
      boundaries <- (0 until count).toVector.traverse { i =>
        val pos = start + 4 * i
        for
          at <- r.u16(pos)
          id <- r.u16(pos + 2)
          font <- fonts.lift(id).toRight(r.invalid(s"missing rich text font $id"))
          _ <- Either.cond(
            // Some Excel 2013 resaves include a final formatting marker immediately after the
            // last UTF-16 code unit. It projects to an empty run and formats no visible text.
            at < text.length || (at == text.length && i == count - 1),
            (),
            r.invalid(s"rich run starts outside string at $at")
          )
        yield at -> (font, properties.lift(id).flatten)
      }
      _ <- Either.cond(
        boundaries.zip(boundaries.drop(1)).forall((a, b) => a._1 < b._1),
        (),
        r.invalid("rich runs out of order")
      )
      phonetics <-
        if (flags & 2) != 0 then
          readPhonetics(r, start + 4 * count, text, fonts.size, bound).map(Some(_))
        else Right(None)
    yield
      val value = boundaries.headOption match
        case None => CellValue.Text(text)
        case Some((first, _)) =>
          val prefix = if first > 0 then Vector(TextRun(text.take(first))) else Vector.empty
          val runs = boundaries.zipWithIndex.map { case ((begin, (font, raw)), i) =>
            val end = boundaries.lift(i + 1).fold(text.length)(_._1)
            TextRun(text.substring(begin, end), Some(font), raw)
          }
          CellValue.RichText(RichText(prefix ++ runs))
      val annotated = phonetics.fold(value) { ph =>
        val rt = value match
          case CellValue.RichText(t) => t
          case _ => RichText.plain(text)
        CellValue.RichText(rt.withPhonetics(domain(ph, fonts, properties)))
      }
      Decoded(annotated, phonetics)

  private def domain(
    ph: Phonetics,
    fonts: Vector[Font],
    properties: Vector[Option[String]]
  ): com.tjclp.xl.richtext.PhoneticText =
    import com.tjclp.xl.richtext.{
      PhoneticStyle,
      PhoneticType,
      PhoneticAlignment,
      PhoneticText,
      PhoneticRun as Ruby
    }
    def style(id: Int, flags: Int) = PhoneticStyle(
      id,
      PhoneticType.fromOrdinal(flags & 3),
      PhoneticAlignment.fromOrdinal((flags >>> 2) & 3),
      fonts.lift(id),
      properties.lift(id).flatten,
      flags & 0xfff0
    )
    val formats = ph.runs.map(r => style(r.fontId, r.flags))
    val common = ph.sharedFormat
      .map(style)
      .orElse(formats.distinct match
        case Vector(one) => Some(one)
        case _ => None)
    PhoneticText(
      ph.text,
      ph.runs
        .zip(formats)
        .map((r, s) =>
          Ruby(r.start, r.baseStart, r.baseLength, Option.unless(common.contains(s))(s))
        ),
      common
    )

  private def native(
    ph: com.tjclp.xl.richtext.PhoneticText,
    base: String,
    fontIds: Map[Font, Int],
    raw: Map[String, Int]
  ): XLResult[Phonetics] =
    import com.tjclp.xl.richtext.PhoneticStyle
    def id(s: PhoneticStyle): Int =
      s.rawFontProperties.flatMap(raw.get).orElse(s.font.flatMap(fontIds.get)).getOrElse(s.fontId)
    ph.validate(base)
      .flatMap(_ =>
        ph.forBinary._2.headOption
          .toLeft(())
          .left
          .map(why => XLError.UnsupportedCapability("encode XLSB", "phonetic text", why))
      )
      .map { _ =>
        val rs = ph.runs.map { r =>
          val s = r.style.orElse(ph.style).getOrElse(PhoneticStyle())
          PhoneticRun(r.readingStart, r.baseStart, r.baseLength, id(s), s.flags)
        }
        val common = ph.style.filter(_ => rs.isEmpty).map(s => id(s) -> s.flags)
        Phonetics(ph.reading, rs, common)
      }

  private def readPhonetics(
    r: Biff12.Record,
    offset: Int,
    base: String,
    fonts: Int,
    limit: Int
  ): XLResult[Phonetics] =
    for
      text <- r.string(offset, limit)
      after = offset + 4 + 2 * text.length
      count <- r.int(after)
      _ <- Either.cond(count >= 0 && count <= max, (), r.invalid("invalid phonetic run count"))
      // Excel writes an array of six-byte run coordinates followed by one font/flags pair.
      // MS-XLSB also documents ten-byte PhRun records with a separate format per run.
      startOfRuns = after + 4
      remaining = r.payloadSize - startOfRuns
      shared = count != 1 && remaining == 6 * count + 4
      _ <- Either.cond(
        shared || remaining == 10 * count,
        (),
        r.invalid("invalid phonetic array size")
      )
      formatAt = startOfRuns + 6 * count
      settings <-
        if shared then (r.u16(formatAt), r.u16(formatAt + 2)).mapN((id, flags) => Some(id -> flags))
        else Right(None)
      _ <- Either.cond(
        settings.forall((font, _) => font < fonts),
        (),
        r.invalid("missing phonetic font")
      )
      runs <- (0 until count).toVector.traverse { i =>
        val at = startOfRuns + (if shared then 6 else 10) * i
        for
          start <- r.u16(at)
          baseStart <- r.u16(at + 2)
          baseLength <- r.u16(at + 4)
          font <- settings.fold(r.u16(at + 6))(p => Right(p._1))
          flags <- settings.fold(r.u16(at + 8))(p => Right(p._2))
          ph = PhoneticRun(start, baseStart, baseLength, font, flags)
          _ <- Either.cond(validRun(ph, text, base, fonts), (), r.invalid("invalid phonetic run"))
        yield ph
      }
      _ <- Either.cond(
        runs.zip(runs.drop(1)).forall((a, b) => a.start < b.start && a.baseStart < b.baseStart),
        (),
        r.invalid("phonetic ranges out of order")
      )
    yield Phonetics(text, runs, settings)

  private def validRun(p: PhoneticRun, phonetic: String, base: String, fontCount: Int): Boolean =
    p.start >= 0 && p.start < phonetic.length && p.baseStart >= 0 && p.baseStart < base.length &&
      p.baseLength >= 0 && p.baseLength <= base.length - p.baseStart &&
      p.fontId >= 0 && p.fontId < fontCount && p.flags >= 0 && p.flags <= 0xffff

  /**
   * Encode a text or rich-text value. `baseFontId` is the effective cell XF's font, used when an
   * explicitly formatted run reverts to inherited formatting.
   */
  def write(
    value: CellValue,
    fonts: Vector[Font],
    baseFontId: Int = 0,
    phonetics: Option[Phonetics] = None
  ): XLResult[Array[Byte]] =
    write(value, fonts.zipWithIndex.reverseIterator.toMap, baseFontId, fonts.size, phonetics)

  def write(
    value: CellValue,
    fontIds: Map[Font, Int],
    baseFontId: Int,
    fontCount: Int,
    phonetics: Option[Phonetics]
  ): XLResult[Array[Byte]] =
    write(value, fontIds, baseFontId, fontCount, phonetics, Map.empty)

  def write(
    value: CellValue,
    fontIds: Map[Font, Int],
    baseFontId: Int,
    fontCount: Int,
    phonetics: Option[Phonetics],
    rawFontIds: Map[String, Int]
  ): XLResult[Array[Byte]] =
    val parsed = value match
      case CellValue.Text(s) => Right(Vector(TextRun(s)))
      case CellValue.RichText(rt) => Right(rt.runs)
      case _ => Left(XLError.StyleError("RichStr requires a text value"))
    for
      runs <- parsed
      text = runs.map(_.text).mkString
      _ <- Either.cond(
        text.length <= max,
        (),
        XLError.StyleError(s"XLSB string exceeds $max UTF-16 code units")
      )
      spans <- runSpans(runs, fontIds, baseFontId, fontCount, rawFontIds)
      saved <- phonetics match
        case Some(raw) => Right(Some(raw))
        case None =>
          value match
            case CellValue.RichText(rt) =>
              rt.phonetics.traverse(native(_, text, fontIds, rawFontIds))
            case _ => Right(None)
      _ <- Either.cond(
        saved.forall(ph =>
          ph.text.length <= max && ph.runs.size <= max && ph.runs.forall(
            validRun(_, ph.text, text, fontCount)
          ) && ph.sharedFormat.forall { (font, flags) =>
            font >= 0 && font < fontCount && flags >= 0 && flags <= 65535 && ph.runs.forall(p =>
              p.fontId == font && p.flags == flags
            )
          }
        ),
        (),
        XLError.StyleError("invalid phonetic runs")
      )
    yield Biff12Out.encode { out =>
      out.byte((if spans.nonEmpty then 1 else 0) | (if saved.isDefined then 2 else 0))
      out.wideString(text)
      if spans.nonEmpty then
        out.int(spans.size)
        spans.foreach { (at, id) =>
          out.short(at)
          out.short(id)
        }
      saved.foreach { ph =>
        out.wideString(ph.text)
        out.int(ph.runs.size)
        ph.runs.foreach { p =>
          out.short(p.start)
          out.short(p.baseStart)
          out.short(p.baseLength)
          if ph.sharedFormat.isEmpty then
            out.short(p.fontId)
            out.short(p.flags)
        }
        ph.sharedFormat.foreach { (font, flags) =>
          out.short(font)
          out.short(flags)
        }
      }
    }

  private def runSpans(
    runs: Vector[TextRun],
    fontIds: Map[Font, Int],
    baseFontId: Int,
    fontCount: Int,
    rawFontIds: Map[String, Int]
  ): XLResult[Vector[(Int, Int)]] =
    final case class State(pos: Int, spans: Vector[(Int, Int)])
    runs
      .foldM(State(0, Vector.empty)) { (state, run) =>
        if run.text.isEmpty then Right(state)
        else
          val id = run.rawRPrXml match
            case Some(xml) =>
              rawFontIds.get(xml).fold(XlsbRunFonts.resolve(xml, fontIds))(Right(_)).map(Some(_))
            case None =>
              run.font match
                case Some(font) =>
                  fontIds
                    .get(font)
                    .toRight(
                      XLError.StyleError(s"rich text font missing from styles table: ${font.name}")
                    )
                    .map(Some(_))
                case None => Right(Option.when(state.pos > 0)(baseFontId))
          id.flatMap { next =>
            Either.cond(
              next.forall(i => i >= 0 && i < fontCount && i <= 65535), {
                // Equal fonts may belong to distinct source runs; MS-XLSB requires only that
                // their UTF-16 offsets increase.
                State(state.pos + run.text.length, state.spans ++ next.map(state.pos -> _))
              },
              XLError.StyleError("invalid rich text font index")
            )
          }
      }
      .map(_.spans)
