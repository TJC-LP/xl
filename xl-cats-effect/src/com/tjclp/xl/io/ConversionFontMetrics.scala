package com.tjclp.xl.io

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.xlsb.XlsbFontMetrics

private[io] object ConversionFontMetrics:
  /**
   * The binary knownFonts flag and the descent tables are an all-workbook contract. Prepare every
   * participating part before adding the flag. A lossy conversion reports omitted metrics.
   */
  def apply(
    src: XlsbImport.Package,
    srcBinary: Boolean,
    out: ConversionPackage,
    binary: Boolean,
    styles: Option[String],
    sheets: Vector[(String, String)],
    dialogs: Set[String],
    loss: (String, String) => Unit
  ): XLResult[Unit] =
    for
      flag <- styles.traverse(p =>
        if srcBinary then src.part(p).flatMap(XlsbFontMetrics.knownBinary(p, _))
        else src.xmlPart(p).map(XlsbFontMetrics.knownXml)
      )
      all <- sheets.traverse { (from, to) =>
        val metrics =
          if srcBinary then src.part(from).flatMap(XlsbFontMetrics.fromBinary(from, _))
          else src.xmlPart(from).flatMap(XlsbFontMetrics.fromXml(from, _))
        metrics.map(v => (from, to, v))
      }
      _ <-
        // The marker describes the data. An XML producer can retain it after removing every
        // descent. Emitting BrtKnownFonts in that case would assert that measurements exist.
        if !all.exists(_._3.present) then Right(())
        else if !binary then
          for
            _ <- all.traverse_((_, to, v) => out.editXml(to)(XlsbFontMetrics.sheetXml(_, v)))
            _ <-
              if flag.contains(true) then out.editXml("xl/styles.xml")(XlsbFontMetrics.styleXml)
              else Right(())
          yield ()
        else
          val measuredGrid = all.exists((path, _, data) => !dialogs(path) && data.present)
          // MS-XLSB requires the record in each worksheet and macro sheet. Dialog sheets can
          // carry a default independently and have no cell table.
          val participating =
            all.filter((path, _, data) => data.present || (measuredGrid && !dialogs(path)))
          val encoded = participating.traverse { (from, to, v) =>
            // Clipboard workbooks can supply the same descent for every measured row
            // without specifying a default. Keep the row measurements in lossy output.
            val inferred = v.default match
              case None =>
                v.rows.valuesIterator.toSet.toList match
                  case value :: Nil => Some(value)
                  case _ => None
              case Some(_) => None
            val metrics = v.copy(default = v.default.orElse(inferred))
            out
              .binaryPart(to)
              .flatMap(b => XlsbFontMetrics.sheetBinary(from, b, metrics))
              .map(bytes => (from, to, bytes, inferred))
          }
          encoded match
            case Left(XLError.UnsupportedCapability(_, where, reason)) =>
              all
                .filter(_._3.present)
                .foreach((p, _, _) => loss(p, s"typographic descents omitted ($where: $reason)"))
              Right(())
            case Left(error) => Left(error)
            case Right(parts) =>
              for
                _ <-
                  if measuredGrid then
                    out.editBinary("xl/styles.bin")(
                      XlsbFontMetrics.styleBinary("xl/styles.bin", _)
                    )
                  else Right(())
                _ <- parts.traverse_((_, to, b, _) => out.editBinary(to)(_ => Right(b)))
              yield parts.foreach { (from, _, _, inferred) =>
                inferred.foreach(n =>
                  loss(
                    from,
                    s"missing sheet-format descent set to the measured row value of $n pixels"
                  )
                )
              }
    yield ()
