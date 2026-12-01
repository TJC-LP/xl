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
    hasMacroSheet: Boolean,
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
        if !all.exists(_._3.present) && !flag.contains(true) then Right(())
        else if !binary then
          for
            _ <- all.traverse_((_, to, v) => out.editXml(to)(XlsbFontMetrics.sheetXml(_, v)))
            _ <-
              if flag.contains(true) then out.editXml("xl/styles.xml")(XlsbFontMetrics.styleXml)
              else Right(())
          yield ()
        else if hasMacroSheet then
          Right(all.foreach { (p, _, v) =>
            if v.present then
              loss(
                p,
                "typographic descent also requires corresponding metrics in every macro sheet"
              )
          })
        else
          val encoded = all.traverse { (from, to, v) =>
            out.binaryPart(to).flatMap(b => XlsbFontMetrics.sheetBinary(from, b, v)).map(to -> _)
          }
          encoded match
            case Left(XLError.UnsupportedCapability(_, where, reason)) =>
              all
                .filter(_._3.present)
                .foreach((p, _, _) => loss(p, s"typographic descents omitted ($where: $reason)"))
              if all.forall(!_._3.present) then styles.foreach(p => loss(p, reason))
              Right(())
            case Left(error) => Left(error)
            case Right(parts) =>
              for
                _ <- out.editBinary("xl/styles.bin")(
                  XlsbFontMetrics.styleBinary("xl/styles.bin", _)
                )
                _ <- parts.traverse_((to, b) => out.editBinary(to)(_ => Right(b)))
              yield ()
    yield ()
