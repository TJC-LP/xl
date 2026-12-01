package com.tjclp.xl.richtext

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.styles.font.Font

enum PhoneticType(val token: String) derives CanEqual:
  case HalfwidthKatakana extends PhoneticType("halfwidthKatakana")
  case FullwidthKatakana extends PhoneticType("fullwidthKatakana")
  case Hiragana extends PhoneticType("Hiragana")
  case NoConversion extends PhoneticType("noConversion")

enum PhoneticAlignment(val token: String) derives CanEqual:
  case NoControl extends PhoneticAlignment("noControl")
  case Left extends PhoneticAlignment("left")
  case Center extends PhoneticAlignment("center")
  case Distributed extends PhoneticAlignment("distributed")

/**
 * Display settings for ruby text. Imported fonts retain their source index and their resolved
 * appearance, including native font properties outside the common Font model.
 */
final case class PhoneticStyle(
  fontId: Int = 0,
  kind: PhoneticType = PhoneticType.FullwidthKatakana,
  alignment: PhoneticAlignment = PhoneticAlignment.Left,
  font: Option[Font] = None,
  rawFontProperties: Option[String] = None,
  reservedFlags: Int = 0
) derives CanEqual:
  private[xl] def flags: Int = (reservedFlags & 0xfff0) | kind.ordinal | (alignment.ordinal << 2)
  private[xl] def portable: PhoneticStyle = copy(
    fontId = if font.isDefined || rawFontProperties.isDefined then 0 else fontId,
    reservedFlags = 0
  )

/**
 * Offsets/lengths count UTF-16 code units. The run's reading ends at the next run's start, or at
 * the end of the reading text. Each run may override the common style in a native XLSB string.
 */
final case class PhoneticRun(
  readingStart: Int,
  baseStart: Int,
  baseLength: Int,
  style: Option[PhoneticStyle] = None
) derives CanEqual

/**
 * Pronunciation text displayed alongside the base cell text. Ruby is independent of the visible
 * text's character formatting; a present style with zero runs is legitimate Excel data.
 */
final case class PhoneticText(
  reading: String,
  runs: Vector[PhoneticRun],
  style: Option[PhoneticStyle] = None
) derives CanEqual:
  /** Excel also uses a reading without explicit segments to annotate the full base string. */
  def effectiveRuns(baseLength: Int): Vector[PhoneticRun] =
    if runs.isEmpty && reading.nonEmpty && baseLength > 0 then Vector(PhoneticRun(0, 0, baseLength))
    else runs
  private[xl] def explicit(baseLength: Int): PhoneticText = copy(runs = effectiveRuns(baseLength))
  def styles: Vector[PhoneticStyle] = (style.toList ++ runs.flatMap(_.style)).distinct.toVector
  def readingAt(i: Int): Option[String] = runs.lift(i).flatMap { r =>
    val until = runs.lift(i + 1).fold(reading.length)(_.readingStart)
    Option.when(r.readingStart >= 0 && until >= r.readingStart && until <= reading.length)(
      reading.substring(r.readingStart, until)
    )
  }
  private[xl] def validate(base: String): XLResult[Unit] =
    val ranges = runs.forall(r =>
      r.readingStart >= 0 && r.readingStart <= reading.length && r.baseStart >= 0 && r.baseStart < base.length && r.baseLength >= 0 && r.baseLength <= base.length - r.baseStart
    )
    val ordered = runs
      .zip(runs.drop(1))
      .forall((a, b) => a.readingStart <= b.readingStart && a.baseStart < b.baseStart)
    val validFonts = (style.toList ++ runs.flatMap(_.style)).forall(s =>
      s.fontId >= 0 && s.fontId <= 65535 && s.reservedFlags >= 0 && s.reservedFlags <= 65535
    )
    Either.cond(
      reading.length <= 32767 && runs.size <= 32767 && ranges && ordered && validFonts,
      (),
      XLError.InvalidArgument(
        "phonetic text",
        "reading offsets, base ranges or font settings are invalid"
      )
    )

  /** BIFF12 offsets must point at reading characters, so it has no physical empty segments. */
  private[xl] def forBinary: (PhoneticText, Vector[String]) =
    val kept = runs.zipWithIndex.collect { case (r, i) if readingAt(i).exists(_.nonEmpty) => r }
    if kept.size == runs.size then this -> Vector.empty
    else copy(runs = kept) -> Vector("empty XML phonetic reading segment")

  private[xl] def mapStyles(f: PhoneticStyle => PhoneticStyle): PhoneticText =
    copy(style = style.map(f), runs = runs.map(r => r.copy(style = r.style.map(f))))
  private[xl] def shifted(by: Int): PhoneticText =
    copy(runs = runs.map(r => r.copy(baseStart = r.baseStart + by)))

object PhoneticText:
  def ruby(
    baseStart: Int,
    baseLength: Int,
    reading: String,
    style: Option[PhoneticStyle] = None
  ): PhoneticText =
    PhoneticText(reading, Vector(PhoneticRun(0, baseStart, baseLength)), style)
  private[richtext] def append(
    left: Option[PhoneticText],
    right: Option[PhoneticText],
    baseOffset: Int
  ): Option[PhoneticText] =
    (left, right) match
      case (_, None) => left
      case (None, Some(b)) => Some(b.shifted(baseOffset))
      case (Some(a), Some(b)) =>
        val common = if a.style == b.style then a.style else None
        def attributed(r: PhoneticRun, fallback: Option[PhoneticStyle]) =
          r.copy(style = r.style.orElse(fallback).filterNot(v => common.contains(v)))
        Some(
          PhoneticText(
            a.reading + b.reading,
            a.runs.map(attributed(_, a.style)) ++ b.runs.map { r =>
              attributed(r, b.style).copy(
                readingStart = a.reading.length + r.readingStart,
                baseStart = baseOffset + r.baseStart
              )
            },
            common
          )
        )
