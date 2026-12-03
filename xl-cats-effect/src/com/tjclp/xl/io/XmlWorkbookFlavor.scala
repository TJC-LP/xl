package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import java.nio.file.Path
import java.util.zip.{ZipFile, ZipInputStream}
import scala.util.Using
import cats.syntax.all.*

import com.tjclp.xl.context.SourceContent
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, WriterConfig, XlsxReader, XlsxWriter, XmlSecurity, XmlUtil}
import com.tjclp.xl.workbooks.Workbook

/**
 * XLSX and XLSM share worksheet data. A change of XML workbook flavor only requires a content-type
 * edit when the caller retains the VBA project, or there was no VBA project.
 */
private[io] object XmlWorkbookFlavor:
  val macroType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
  private def main(types: ContentTypes) =
    types.overrides.find((_, t) => t.equalsIgnoreCase(macroType) || t == XmlUtil.ctWorkbook)

  private def sourceType(content: SourceContent): XLResult[ContentTypes] =
    val bytes = content.physical match
      case SourceContent.OnDisk(path) =>
        Using.resource(new ZipFile(path.toFile)) { z =>
          new XlsbImport.Package(z, XlsxReader.ReaderConfig.default).part("[Content_Types].xml")
        }
      case SourceContent.InMemory(data) =>
        Using.resource(new ZipInputStream(new ByteArrayInputStream(SourceContent.rawArray(data)))) {
          zip =>
            Iterator
              .continually(Option(zip.getNextEntry))
              .takeWhile(_.nonEmpty)
              .flatten
              .find(_.getName == "[Content_Types].xml")
              .toRight(XLError.InvalidWorkbook("missing source content types"))
              .map(_ => zip.readAllBytes())
        }
    bytes
      .flatMap(b =>
        XmlSecurity
          .parseSafe(new String(b, java.nio.charset.StandardCharsets.UTF_8), "[Content_Types].xml")
      )
      .flatMap(x => ContentTypes.fromXml(x).left.map(XLError.ParseError("[Content_Types].xml", _)))

  def write(
    wb: Workbook,
    path: Path,
    wantedMacro: Boolean,
    config: WriterConfig
  ): XLResult[XlsxWriter.WriteReport] =
    scala.util
      .Try {
        for
          types <- wb.sourceContext.traverse(ctx => sourceType(ctx.content))
          primary = types.flatMap(main)
          currentMacro = primary.exists(_._2.equalsIgnoreCase(macroType))
          hasMacros = types.exists(t =>
            (t.overrides.valuesIterator ++ t.defaults.valuesIterator).exists(
              _.equalsIgnoreCase("application/vnd.ms-office.vbaProject")
            )
          )
          result <-
            if !wantedMacro && hasMacros then
              Left(
                XLError.UnsupportedCapability(
                  "write XLSX",
                  "VBA project",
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
