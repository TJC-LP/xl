package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.sheets.SheetView

/** BrtBeginWsView has one current zoom and three remembered per-mode percentage values. */
private[xl] final case class XlsbViewScales(active: Int, normal: Int, preview: Int, layout: Int):
  def remembered(value: Int): Option[Int] = Option.when(SheetView.validZoom(value))(value)

  def omitted: Vector[String] =
    Vector("Normal" -> normal, "Page Break Preview" -> preview, "Page Layout" -> layout).collect {
      case (name, n) if n != 0 && !SheetView.validZoom(n) =>
        s"cached $name zoom $n% is outside 10–400% and was omitted"
    }

private[xl] object XlsbViewScales:
  def read(r: Biff12.Record): XLResult[XlsbViewScales] =
    import XlsbStyleRecords.u16
    (r.u16(18), r.u16(20), r.u16(22), r.u16(24)).mapN(XlsbViewScales.apply)
