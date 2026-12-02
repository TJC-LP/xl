package com.tjclp.xl.styles.font

import com.tjclp.xl.styles.color.Color

/** Font styling for cell text */
final case class Font(
  name: String = "Calibri",
  sizePt: Double = 11.0,
  bold: Boolean = false,
  italic: Boolean = false,
  underline: Underline = Underline.None,
  color: Option[Color] = None,
  @scala.annotation.experimental @scala.annotation.unroll strike: Boolean = false,
  @scala.annotation.experimental @scala.annotation.unroll script: FontScript = FontScript.Baseline
):
  require(sizePt > 0, s"Font size must be positive, got: $sizePt")
  require(name.nonEmpty, "Font name cannot be empty")

  def withName(n: String): Font = copy(name = n)
  def withSize(size: Double): Font = copy(sizePt = size)
  def withBold(b: Boolean = true): Font = copy(bold = b)
  def withScript(value: FontScript): Font = copy(script = value)
  def withStrike(value: Boolean = true): Font = copy(strike = value)
  def withItalic(i: Boolean = true): Font = copy(italic = i)
  def withUnderline(u: Underline): Font = copy(underline = u)
  def withColor(c: Color): Font = copy(color = Some(c))
  def clearColor: Font = copy(color = None)

object Font:
  val default: Font = Font()
