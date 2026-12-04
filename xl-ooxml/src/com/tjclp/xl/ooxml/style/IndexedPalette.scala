package com.tjclp.xl.ooxml.style

import scala.xml.Elem

import com.tjclp.xl.styles.color.{Color, ThemePalette}

/**
 * Excel's workbook-specific overrides of the 64 indexed colors. Slots 64 and 65 remain automatic.
 */
private[xl] final class IndexedPalette private (overrides: Map[Int, Color]):
  def isCustom: Boolean = overrides.nonEmpty

  def resolve(index: Int, tint: Double): Option[Color] =
    overrides.get(index).orElse(ColorHelpers.indexedColorToRgb(index)).collect {
      case Color.Rgb(argb) => Color.Rgb(ThemePalette.applyTint(argb, tint))
    }

private[xl] object IndexedPalette:
  val standard = new IndexedPalette(Map.empty)

  def fromColors(colors: Option[Elem]): IndexedPalette =
    val rows = colors.iterator.flatMap(_ \ "indexedColors" \ "rgbColor")
    val overrides = rows.iterator
      .take(64)
      .zipWithIndex
      .flatMap { case (node, index) =>
        val hex = node \@ "rgb"
        Option
          .when(hex.length == 8 || hex.length == 6)(hex)
          .flatMap(s => scala.util.Try(java.lang.Long.parseUnsignedLong(s, 16).toInt).toOption)
          .map(rgb => Color.Rgb(0xff000000 | rgb))
          .filterNot(c => ColorHelpers.indexedColorToRgb(index).contains(c))
          .map(index -> _)
      }
      .toMap
    if overrides.isEmpty then standard else new IndexedPalette(overrides)
