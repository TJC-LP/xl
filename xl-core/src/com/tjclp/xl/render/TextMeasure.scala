package com.tjclp.xl.render

import com.tjclp.xl.styles.font.Font

import java.awt.{Font as AwtFont, Graphics2D}
import java.awt.image.BufferedImage
import java.util.concurrent.atomic.AtomicBoolean

/**
 * JVM text measurement: AWT FontMetrics with a pure heuristic fallback.
 *
 * The ONLY place `java.awt` may be imported in xl-core (ADR-016): renderers reach font metrics
 * through [[RenderUtils.measureTextWidth]], so this backend can be swapped for the pure
 * [[RenderUtils.estimateTextWidth]] heuristic on platforms without AWT (Scala Native / Scala.js,
 * wave B1).
 */
private[xl] object TextMeasure:

  /** Graphics context for text measurement (lazy, with headless fallback). */
  private lazy val graphics: Option[Graphics2D] =
    try
      // Default AWT to headless unless the embedder explicitly chose otherwise. Font metrics
      // don't need a display, and non-headless AWT (notably on macOS) starts a non-daemon
      // AWT-Shutdown thread that keeps script JVMs alive after main completes — any script
      // calling toHtml/toSvg would hang at exit. GUI embedders that need a display can set
      // -Djava.awt.headless=false (or initialize their toolkit before calling xl rendering).
      if System.getProperty("java.awt.headless") == null then
        System.setProperty("java.awt.headless", "true")
      val img = new BufferedImage(1, 1, BufferedImage.TYPE_INT_ARGB)
      Some(img.createGraphics())
    catch case _: Throwable => None // Headless environment (catches UnsatisfiedLinkError too)

  /** Set once AWT font metrics have failed in this process; every later call estimates. */
  private val awtFailed = new AtomicBoolean(false)

  /** Measure text width using AWT FontMetrics, with fallback estimation. */
  def measureTextWidth(text: String, font: Option[Font]): Int =
    graphics match
      case Some(g) =>
        measuredOr(text, font, awtFailed) {
          g.setFont(toAwtFont(font))
          g.getFontMetrics.stringWidth(text)
        }
      case None =>
        RenderUtils.estimateTextWidth(text, font)

  private val digitWidths = new java.util.concurrent.ConcurrentHashMap[Font, Option[Int]]()

  /**
   * #975: the widest digit `0`-`9` of `font`, in pixels at 96 DPI, the unit Excel counts a column's
   * width in when that font is the workbook's Normal font. Excel's own Calibri 11 is 7 by
   * definition. Any other font is measured only when the host really has it installed (AWT answers
   * an unknown family with its logical `Dialog` font, whose digits say nothing about the workbook),
   * so a host without the font and a host without AWT agree: `None`, and the caller keeps Calibri
   * 11's 7. A measurement approximates Excel's, which rasterises the digits itself.
   */
  def maxDigitWidthPx(font: Font): Option[Int] =
    // Excel's own Normal font, whatever its colour or underline: a fixed answer, no AWT
    if font.name.equalsIgnoreCase("Calibri") && font.sizePt == 11.0 && !font.bold && !font.italic
    then Some(CalibriDigitPx)
    else
      digitWidths.computeIfAbsent(
        font,
        f =>
          graphics match
            case Some(g) if !awtFailed.get =>
              try
                val awt = toAwtFont(Some(f))
                if !awt.getFamily.equalsIgnoreCase(f.name) then None
                else
                  g.setFont(awt)
                  val metrics = g.getFontMetrics
                  Some(('0' to '9').map(metrics.charWidth).max).filter(_ > 0)
              catch
                case _: (InternalError | LinkageError | Exception) =>
                  awtFailed.set(true)
                  None
            case _ => None
      )

  /** Max digit width of Calibri 11 at 96 DPI (the OOXML/POI column-width convention). */
  val CalibriDigitPx: Int = 7

  /**
   * `awt`, or the [[RenderUtils.estimateTextWidth]] heuristic when it fails or has failed before
   * (`failed`). A graphics context can exist on a host whose fonts cannot load (a slim JRE with no
   * fontconfig): the first metrics call then throws `InternalError` from the font manager, or a
   * `LinkageError` when its native library is missing, neither of which `scala.util.Try` catches.
   * Once one fails, every measurement in the process estimates, so two widths a caller compares
   * (text and the digit `0`, #869) never come from different backends. Out-of-memory and other VM
   * errors still propagate.
   */
  private[render] def measuredOr(text: String, font: Option[Font], failed: AtomicBoolean)(
    awt: => Int
  ): Int =
    if failed.get then RenderUtils.estimateTextWidth(text, font)
    else
      try awt
      catch
        case _: (InternalError | LinkageError | Exception) =>
          failed.set(true)
          RenderUtils.estimateTextWidth(text, font)

  /**
   * Convert our Font to AWT Font for text measurement.
   *
   * Uses pixel-equivalent sizes (pt * 4/3) to match SVG rendering, which uses pixel sizes. This
   * ensures text measurements match actual SVG output widths for accurate wrapping.
   */
  def toAwtFont(font: Option[Font]): AwtFont =
    font match
      case Some(f) =>
        val style =
          (if f.bold then AwtFont.BOLD else 0) | (if f.italic then AwtFont.ITALIC else 0)
        // Convert pt to px (pt * 4/3) to match SVG rendering
        val fontSizePx = RenderUtils.scriptSize(f, (f.sizePt * 4.0 / 3.0).toInt.toDouble).toInt
        new AwtFont(f.name, style, fontSizePx)
      case None =>
        // DefaultFontSize is 11pt = ~15px
        val defaultSizePx = (RenderUtils.DefaultFontSize * 4.0 / 3.0).toInt
        new AwtFont("Calibri", AwtFont.PLAIN, defaultSizePx)
