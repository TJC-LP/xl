package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import java.nio.file.Path
import java.util.zip.{ZipFile, ZipInputStream}
import scala.util.Using
import cats.syntax.all.*

import com.tjclp.xl.context.SourceContent
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{
  ContentTypes,
  Relationships,
  SheetKinds,
  WriterConfig,
  XlsxReader,
  XlsxWriter,
  XmlSecurity,
  XmlUtil
}
import com.tjclp.xl.workbooks.Workbook

/**
 * XLSX and XLSM share worksheet data. A change of XML workbook flavor only requires a content-type
 * edit when the caller retains the VBA project, or there was no VBA project.
 */
private[io] object XmlWorkbookFlavor:
  val macroType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
  private def main(types: ContentTypes) =
    types.overrides.find((_, t) => t.equalsIgnoreCase(macroType) || t == XmlUtil.ctWorkbook)

  private def sourceXml(content: SourceContent, part: String): XLResult[scala.xml.Elem] =
    val bytes = content.physical match
      case SourceContent.OnDisk(path) =>
        Using.resource(new ZipFile(path.toFile)) { z =>
          new XlsbImport.Package(z, XlsxReader.ReaderConfig.default).part(part)
        }
      case SourceContent.InMemory(data) =>
        Using.resource(new ZipInputStream(new ByteArrayInputStream(SourceContent.rawArray(data)))) {
          zip =>
            Iterator
              .continually(Option(zip.getNextEntry))
              .takeWhile(_.nonEmpty)
              .flatten
              .find(_.getName == part)
              .toRight(XLError.InvalidWorkbook(s"missing source part $part"))
              .flatMap { entry =>
                try
                  Right(
                    com.tjclp.xl.io.streaming.ZipEntryGuard
                      .wrap(zip, entry, XlsxReader.ReaderConfig.default)
                      .readAllBytes()
                  )
                catch case e: com.tjclp.xl.io.streaming.ZipEntryGuard.LimitExceeded => Left(e.error)
              }
        }
    bytes
      .flatMap(b =>
        XmlSecurity
          .parseSafe(new String(b, java.nio.charset.StandardCharsets.UTF_8), part)
      )

  def write(
    wb: Workbook,
    path: Path,
    wantedMacro: Boolean,
    config: WriterConfig
  ): XLResult[XlsxWriter.WriteReport] =
    scala.util
      .Try {
        for
          types <- wb.sourceContext.traverse(ctx =>
            sourceXml(ctx.content, "[Content_Types].xml").flatMap(x =>
              ContentTypes.fromXml(x).left.map(XLError.ParseError("[Content_Types].xml", _))
            )
          )
          primary = types.flatMap(main)
          currentMacro = primary.exists(_._2.equalsIgnoreCase(macroType))
          hasMacros = types.exists(t =>
            (t.overrides.valuesIterator ++ t.defaults.valuesIterator).exists(
              _.equalsIgnoreCase("application/vnd.ms-office.vbaProject")
            )
          )
          hasXlm <- (wb.sourceContext, primary) match
            case (Some(ctx), Some((owner, _)))
                if !wantedMacro && !hasMacros && ctx.preservedSheetNames.nonEmpty =>
              val rels = ConversionPackage.relsPath(owner.stripPrefix("/"))
              sourceXml(ctx.content, rels)
                .flatMap(xml => Relationships.fromXml(xml).left.map(XLError.ParseError(rels, _)))
                .map(
                  _.relationships.exists(r => SheetKinds.preservedKind(r.`type`).exists(_.isMacro))
                )
            case _ => Right(false)
          result <-
            if !wantedMacro && (hasMacros || hasXlm) then
              Left(
                XLError.UnsupportedCapability(
                  "write XLSX",
                  if hasMacros then "VBA project" else "Excel 4.0 macro sheets",
                  "Use .xlsm or .xlsb, or select WorkbookConversion.Policy.AllowLoss."
                )
              )
            else if wantedMacro == currentMacro then XlsxWriter.writeWithReport(wb, path, config)
            else
              for
                encoded <- XlsxWriter.writeToBytesWithReport(wb, config)
                archive <- ConversionPackage.from(ConversionPackage.unzip(encoded._1))
                _ = archive.contentType(
                  primary.fold("xl/workbook.xml")(_._1.stripPrefix("/")),
                  if wantedMacro then macroType else XmlUtil.ctWorkbook
                )
                _ <- archive.write(path, config.compression)
              yield encoded._2
        yield result
      }
      .toEither
      .left
      .map(e => XLError.IOError(e.toString))
      .flatten
