package com.tjclp.xl.ooxml.xlsb

import java.math.{BigDecimal as JDecimal}
import com.tjclp.xl.error.{XLError, XLResult}

/** IEEE binary64 storage with Excel's Xnum restrictions (§2.5.172). */
private[xl] object XlsbNumber:
  final case class Projection(value: Double, decimal: BigDecimal, absoluteError: Option[JDecimal])

  def normalOrZero(value: Double): Boolean =
    value.isFinite && (value == 0.0 || math.abs(value) >= java.lang.Double.MIN_NORMAL) &&
      java.lang.Double.doubleToRawLongBits(value) != Long.MinValue

  /** BigDecimal.doubleValue chooses the nearest binary64 value with ties to even. */
  def nearest(n: BigDecimal, location: String): XLResult[Projection] =
    val d = n.bigDecimal.doubleValue()
    if !normalOrZero(d) || d == 0.0 && n.signum != 0 then
      Left(XLError.InvalidWorkbook(s"$location is outside Excel's finite normal binary64 range"))
    else
      val decimal = BigDecimal.decimal(d)
      // The ordinary shortest decimal spelling is what xl and Excel expose for a stored value.
      // Also accept the *exact* decimal expansion of those same bits without recording a loss.
      val error =
        if decimal == n then None
        else
          val delta = new JDecimal(d).subtract(n.bigDecimal).abs()
          Option.when(delta.signum() != 0)(delta)
      Right(Projection(d, decimal, error))

  def exact(n: BigDecimal, location: String): XLResult[Double] = nearest(n, location).flatMap { v =>
    Either.cond(
      v.absoluteError.isEmpty,
      v.value,
      XLError.InvalidWorkbook(s"$location cannot be represented by an XLSB number: $n")
    )
  }
