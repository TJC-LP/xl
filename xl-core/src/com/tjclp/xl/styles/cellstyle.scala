package com.tjclp.xl.styles

import scala.annotation.{experimental, unroll}

import com.tjclp.xl.styles.alignment.Align
import com.tjclp.xl.styles.border.Border
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.{Font, Underline}
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * Complete cell style combining all formatting aspects.
 */

/**
 * Complete cell style combining all formatting aspects
 *
 * @param font
 *   Font styling
 * @param fill
 *   Background fill
 * @param border
 *   Cell borders
 * @param numFmt
 *   Number format (semantic type for programmatic use)
 * @param numFmtId
 *   Raw Excel format ID (for byte-perfect preservation from source files)
 * @param align
 *   Cell alignment
 */
final case class CellStyle(
  font: Font = Font.default,
  fill: Fill = Fill.default,
  border: Border = Border.none,
  numFmt: NumFmt = NumFmt.General,
  numFmtId: Option[Int] = None,
  align: Align = Align.default,
  @experimental @unroll protection: Option[com.tjclp.xl.protection.CellProtection] = None
):
  def withFont(f: Font): CellStyle = copy(font = f)
  def withFill(f: Fill): CellStyle = copy(fill = f)
  def withBorder(b: Border): CellStyle = copy(border = b)
  def withNumFmt(n: NumFmt): CellStyle = copy(numFmt = n, numFmtId = None)
  def withProtection(p: com.tjclp.xl.protection.CellProtection): CellStyle =
    copy(protection = Some(p))
  def effectiveProtection: com.tjclp.xl.protection.CellProtection =
    protection.getOrElse(com.tjclp.xl.protection.CellProtection())
  def withAlign(a: Align): CellStyle = copy(align = a)

  /**
   * Set the font underline (single, double, accounting variants, or `Underline.None` to clear),
   * keeping every other font property (GH-465). Equivalent to `withFont(font.withUnderline(u))`.
   */
  def withUnderline(u: Underline): CellStyle = withFont(font.withUnderline(u))

  /** Set explicit numFmt ID with semantic type (advanced use) */
  def withNumFmtId(id: Int, fmt: NumFmt): CellStyle = copy(numFmt = fmt, numFmtId = Some(id))

  /**
   * Memoized canonical key for style deduplication.
   *
   * Two styles with the same key are structurally equivalent and should map to the same style index
   * in styles.xml. Computed once and cached for performance.
   */
  lazy val canonicalKey: String =
    val fontKey =
      s"F:${font.name},${font.sizePt},${font.bold},${font.italic},${font.underline},${font.color}" + (if font.strike
                                                                                                      then
                                                                                                        ",strike"
                                                                                                      else
                                                                                                        "")
    val fillKey = s"FL:${fill}"
    val borderKey =
      s"B:${border.left},${border.right},${border.top},${border.bottom}" +
        Option
          .when(border.diagonal != com.tjclp.xl.styles.border.DiagonalBorder.none)(
            s"|D:${border.diagonal}"
          )
          .getOrElse("") +
        border.sourceXml.fold("")(x => s"|BX${x.length}:$x")
    // A built-in slot is formatting data: for example IDs 5–8 all project to Currency but
    // have distinct locale-sensitive presentations. Custom declaration IDs remain interchangeable.
    val builtIn = numFmtId.filter(i =>
      i >= 0 && i < NumFmt.FirstCustomId && !NumFmt.builtInId(numFmt).contains(i)
    )
    val numFmtKey = s"N:${numFmt}" + builtIn.fold("")(i => s"@builtin$i")
    val alignKey =
      s"A:${align.horizontal},${align.vertical},${align.wrapText},${align.indent},${align.textRotation}"
    s"$fontKey|$fillKey|$borderKey|$numFmtKey|$alignKey" + protection.fold("")(p =>
      s"|P:${p.locked},${p.hidden}"
    )

object CellStyle:
  val default: CellStyle = CellStyle()

  /**
   * Generate canonical key for style deduplication (backward compatibility).
   *
   * Delegates to the memoized instance method for performance.
   */
  def canonicalKey(style: CellStyle): String = style.canonicalKey
