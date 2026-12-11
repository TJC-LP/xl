package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.styles.font.Font

private[xl] object XlsbEditedCell:
  def cacheOnly(before: Option[CellValue], after: Option[CellValue]): Boolean =
    (before, after) match
      case (Some(a: CellValue.Formula), Some(b: CellValue.Formula)) =>
        a.expression == b.expression && a.kind == b.kind
      case _ => false

  /**
   * #949: an edit that changes one known plain value into another, neither a formula. Inside a
   * legacy array's area that is the cached element of a member cell (a PtgExp record), which the
   * anchor's recalculation rewrites: a cache update, the array untouched.
   */
  def valueOnly(before: Option[CellValue], after: Option[CellValue]): Boolean =
    (before, after) match
      case (Some(_: CellValue.Formula), _) | (_, Some(_: CellValue.Formula)) => false
      // both known: an edit with no previous value (a streamed patch) is not a member update
      case (Some(_), Some(_)) => true
      case _ => false

  /**
   * Change only the cached result. A shared/array dependent's PtgExp and any tokens XL cannot
   * author retain exactly their source bytes. A what-if table anchor can carry a scalar record.
   */
  private def updateCache(
    r: Biff12.Record,
    cell: CellValue.Formula,
    header: Array[Byte],
    date1904: Boolean
  ): XLResult[Array[Byte]] =
    if r.kind < 8 || r.kind > 11 then
      XlsbWriter.cachedScalarRecord(cell.cachedValue.getOrElse(CellValue.Empty), header, date1904)
    else
      val flagsAt = r.kind match
        case 8 =>
          r.int(8)
            .flatMap(n =>
              Either
                .cond(n >= 0 && n < 32768, 12 + 2 * n, r.invalid("invalid cached formula string"))
            )
        case 9 => Right(16)
        case _ => Right(9)
      for
        off <- flagsAt
        low <- r.byte(off)
        high <- r.byte(off + 1)
        tokens = r.payloadBytes.drop(off + 2)
        frame <- XlsbCalculation.cachedRecord(
          cell.cachedValue,
          header,
          tokens,
          cell.cachedValue.isEmpty || (low & 2) != 0,
          date1904
        )
      yield
        val at = frame.length - tokens.length - 2
        frame(at) = (if cell.cachedValue.isEmpty then low | 2 else low).toByte
        frame(at + 1) = high.toByte
        frame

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
    date1904: Boolean,
    rawFontIds: Map[String, Int] = Map.empty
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
        case Some(r) if cacheOnly(previous.map(_.value), Some(cell.value)) =>
          cell.value match
            case f: CellValue.Formula => updateCache(r, f, h, date1904)
            case _ => Left(r.invalid("invalid formula cache edit"))
        // #949: a legacy array member, a formula record (PtgExp) holding a plain value in the
        // model: its new element is the record's cache, its tokens kept
        case Some(r)
            if r.kind >= 8 && r.kind <= 11 && valueOnly(previous.map(_.value), Some(cell.value)) =>
          updateCache(r, CellValue.Formula("", Some(cell.value)), h, date1904)
        case _ =>
          cell.value match
            case f: CellValue.Formula =>
              XlsbCalculation.formulaRecord(f, cell.ref, h, context, date1904)
            case rich: CellValue.RichText =>
              val fontId = baseFont.fold(0)(font => fonts.indexOf(font).max(0))
              XlsbRichString
                .write(
                  rich,
                  fonts.zipWithIndex.reverseIterator.toMap,
                  fontId,
                  fonts.size,
                  None,
                  rawFontIds
                )
                .map { data =>
                  Biff12Out.encode(
                    _.record(62, Biff12Out.encode(p => { p.bytes(h); p.bytes(data) }))
                  )
                }
            case value => XlsbWriter.literalRecord(value, h, date1904)
