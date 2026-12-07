package com.tjclp.xl.styles.font

/** Vertical position of glyphs relative to the ordinary text baseline. */
enum FontScript(val token: String) derives CanEqual:
  case Baseline extends FontScript("baseline")
  case Superscript extends FontScript("superscript")
  case Subscript extends FontScript("subscript")

object FontScript:
  def fromToken(value: String): Option[FontScript] = values.find(_.token == value)
