package com.tjclp.xl.cells

/**
 * A cell number as canonical text, total and bounded (#780, #797).
 *
 * Value-equal numbers (`4.20`, `4.2`) give the same text. A number whose stripped scale is within
 * ±[[MaxPlainScale]] (every double, and more) is written plainly without trailing zeros (`4.2`,
 * `1000`), as `toPlainString` writes it; any other in scientific notation (`1E+999999999`), where
 * `toPlainString` would build a string of up to two billion characters. Where `stripTrailingZeros`
 * throws (`100E+2147483647`), the zeros are counted in a `Long` exponent instead.
 *
 * Every number-to-text path that is not a number format (headers, JSON lexemes, formula literals,
 * criteria keys) uses this, so none of them can stall or throw on an extreme exponent.
 */
object NumberText:

  /** The largest scale magnitude [[canonical]] writes in plain notation. */
  val MaxPlainScale: Long = 400L

  /** `n` as canonical text: see [[NumberText]]. */
  def canonical(n: BigDecimal): String =
    stripped(n) match
      case Some(s) if math.abs(s.scale.toLong) <= MaxPlainScale => s.toPlainString
      case Some(s) => s.toString
      case None => scientific(n.bigDecimal)

  /**
   * `n` without trailing zeros, or `None` when the stripped form's scale does not fit an `Int`
   * (`100E+2147483647`), where `BigDecimal.stripTrailingZeros` throws. Every value-equal number has
   * the same stripped form, so all of them get `None`. Stripping removes fewer zeros than the
   * precision, so a scale at least that far above `Int.MinValue` never overflows and skips the
   * `Try`.
   */
  def stripped(n: BigDecimal): Option[java.math.BigDecimal] =
    val bd = n.bigDecimal
    if bd.scale.toLong - bd.precision > Int.MinValue.toLong then Some(bd.stripTrailingZeros)
    else scala.util.Try(bd.stripTrailingZeros).toOption

  /** `bd` as `<d>[.<digits>]E<sign><exponent>`, its trailing zeros moved into a `Long` exponent. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def scientific(bd: java.math.BigDecimal): String =
    var unscaled = bd.unscaledValue
    var exponent = -bd.scale.toLong
    if unscaled.signum == 0 then "0"
    else
      var divided = unscaled.divideAndRemainder(java.math.BigInteger.TEN)
      while divided(1).signum == 0 do
        unscaled = divided(0)
        exponent += 1
        divided = unscaled.divideAndRemainder(java.math.BigInteger.TEN)
      val digits = unscaled.abs.toString
      val sign = if unscaled.signum < 0 then "-" else ""
      val mantissa =
        if digits.length == 1 then digits else s"${digits.charAt(0)}.${digits.substring(1)}"
      val adjusted = exponent + digits.length - 1
      s"$sign${mantissa}E${if adjusted < 0 then "-" else "+"}${math.abs(adjusted)}"
