package com.tjclp.xl.ooxml.xlsb

import java.util.Locale
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.FormulaStorage

/**
 * Append the hidden name rows required by newly authored XLSB future functions. No existing BrtName
 * or name index moves. The returned Book provides contexts including the allocations.
 */
private[xl] object XlsbFutureSymbols:
  def append(
    path: String,
    source: Array[Byte],
    expressions: IterableOnce[String]
  ): XLResult[(Array[Byte], XlsbParts.Book)] =
    XlsbParts.workbook(path, source, model = true).flatMap { book =>
      val existing = book.tables.names.iterator.map(_.name.toUpperCase(Locale.ROOT)).toSet
      val names = expressions.iterator
        .flatMap(FormulaStorage.binarySymbols)
        .filterNot(n => existing(n.toUpperCase(Locale.ROOT)))
        .toVector
        .distinctBy(_.toUpperCase(Locale.ROOT))
      if names.isEmpty then Right(source -> book)
      else if names.exists(_.length > 255) then
        Left(XLError.InvalidWorkbook("XLSB formula identifier exceeds 255 code units"))
      else
        for
          position <- Biff12.fold(path, source, 131, 132, 0) { (at, r) =>
            Right(r.kind match
              case 144 | 666 | 354 | 39 => r.endOffset
              case _ => at)
          }
          _ <- Either.cond(
            position > 0,
            (),
            XLError.ParseError(path, "missing insertion point for binary defined names")
          )
          records = Biff12Out
            .encode(out => names.foreach(n => out.record(39, XlsbCalculation.symbolRecord(n))))
          bytes = XlsbRecordEdits.replace(
            source,
            Vector(XlsbRecordEdits.Replacement(position, position, records))
          )
          updated <- XlsbParts.workbook(path, bytes, model = true)
        yield bytes -> updated
    }
