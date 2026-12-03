package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.styles.font.Font

private[xl] object XlsbEditedCell:
  /**
   * For a formatting-only edit retain the complete original value, including formula tokens, rich
   * runs, phonetics and formula flags. Only the 24-bit XF changes.
   */
  def encode(
    cell: Cell,
    previous: Option[Cell],
    original: Option[Biff12.Record],
    header: Array[Byte],
    xf: Int,
    fonts: Vector[Font],
    baseFont: Option[Font],
    context: XlsbFormula.Context,
    date1904: Boolean
  ): XLResult[Array[Byte]] =
    if header.length != 8 || xf < 0 || xf > 0xffffff then
      Left(XLError.InvalidWorkbook("invalid BIFF12 cell header"))
    else
      val h = header.clone()
      h(4) = xf.toByte; h(5) = (xf >>> 8).toByte; h(6) = (xf >>> 16).toByte
      original match
        case Some(r) if previous.exists(_.value == cell.value) =>
          val bytes = r.payloadBytes
          System.arraycopy(h, 0, bytes, 0, 8)
          Right(Biff12Out.encode(_.record(r.kind, bytes)))
        case _ =>
          cell.value match
            case f: CellValue.Formula =>
              XlsbCalculation.formulaRecord(f, cell.ref, h, context, date1904)
            case rich: CellValue.RichText =>
              val fontId = baseFont.fold(0)(font => fonts.indexOf(font).max(0))
              XlsbRichString.write(rich, fonts, fontId).map { data =>
                Biff12Out.encode(_.record(62, Biff12Out.encode(p => { p.bytes(h); p.bytes(data) })))
              }
            case value => XlsbWriter.literalRecord(value, h, date1904)
