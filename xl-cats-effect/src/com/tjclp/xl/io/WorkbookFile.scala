package com.tjclp.xl.io

import java.nio.file.Path
import java.util.Locale
import java.util.zip.ZipFile
import scala.util.Using

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, WriterConfig, XlsxReader, XlsxWriter, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.workbooks.Workbook

/** Shared file-format dispatch for the effect and guarded CLI interpreters. */
private[xl] object WorkbookFile:
  private val binaryTypes =
    Set("application/vnd.ms-excel.sheet.binary.macroenabled.main", "application/vnd.ms-excel.main")
  private def fileName(path: Path) =
    Option(path.getFileName).fold("")(_.toString.toLowerCase(Locale.ROOT))

  /**
   * Excel normally spells its main part workbook.xml or workbook.bin; relocated and ambiguous
   * packages are identified by the declared type of the target of the officeDocument relationship.
   */
  def binary(zip: ZipFile, config: ReaderConfig): XLResult[Boolean] =
    declaredBinary(zip, config) match
      case Left(e) =>
        // A small streaming budget may be intended for the SST itself. Where the format is
        // unambiguous, let that reader enforce its budget on the part the caller requested.
        val xml = Option(zip.getEntry("xl/workbook.xml")).isDefined
        val bin = Option(zip.getEntry("xl/workbook.bin")).isDefined
        if xml != bin then Right(bin) else Left(e)
      case success => success

  private def declaredBinary(zip: ZipFile, config: ReaderConfig): XLResult[Boolean] =
    val pkg = new XlsbImport.Package(zip, config)
    if Option(zip.getEntry("[Content_Types].xml")).isEmpty then Right(false)
    else
      for
        xml <- pkg.xmlPart("[Content_Types].xml")
        types <- ContentTypes.fromXml(xml).left.map(XLError.ParseError("[Content_Types].xml", _))
        declared = types.overrides.valuesIterator ++ types.defaults.valuesIterator
        result <-
          if !declared.exists(t => binaryTypes(t.toLowerCase(Locale.ROOT))) then Right(false)
          else
            for
              root <- pkg.relationships("_rels/.rels")
              rel <- root
                .findByType(XmlUtil.relTypeOfficeDocument)
                .toRight(XLError.InvalidWorkbook("missing officeDocument"))
              path <- pkg.target("", rel)
              typ = types.overrides
                .get("/" + path)
                .orElse(types.defaults.get(path.split('.').lastOption.getOrElse("")))
            yield typ.exists(t => binaryTypes(t.toLowerCase(Locale.ROOT)))
      yield result

  def binary(path: Path, config: ReaderConfig): Boolean =
    Using(new ZipFile(path.toFile))(zip => binary(zip, config)).toOption
      .flatMap(_.toOption)
      .getOrElse(fileName(path).endsWith(".xlsb"))

  def read(path: Path, config: ReaderConfig): XLResult[XlsxReader.ReadResult] =
    if binary(path, config) then
      XlsbImport.readPreserving(path, config).map(XlsxReader.ReadResult(_, Vector.empty))
    else XlsxReader.readWithWarnings(path, config)

  def binaryDestination(path: Path): Boolean = fileName(path).endsWith(".xlsb")

  def binaryOutput(wb: Workbook, path: Path): Boolean =
    val name = fileName(path)
    name.endsWith(".xlsb") || (wb.sourceContext.exists(_.xlsb.nonEmpty) && !name.endsWith(
      ".xlsx"
    ) && !name.endsWith(".xlsm"))

  def write(wb: Workbook, path: Path, config: WriterConfig): XLResult[XlsxWriter.WriteReport] =
    val destinationBinary = binaryOutput(wb, path)
    if wb.sourceContext.exists(ctx => ctx.xlsb.nonEmpty != destinationBinary) then
      WorkbookConversion
        .writeSync(wb, path, WorkbookConversion.Policy.Strict, config)
        .map(_ => XlsxWriter.WriteReport.empty)
    else if !destinationBinary then
      val name = fileName(path)
      if name.endsWith(".xlsm") || name.endsWith(".xlsx") then
        XmlWorkbookFlavor.write(wb, path, name.endsWith(".xlsm"), config)
      else XlsxWriter.writeWithReport(wb, path, config)
    else if config != WriterConfig.default then
      Left(
        XLError.UnsupportedCapability(
          "write XLSB",
          "custom writer configuration",
          "Use the binary writer defaults"
        )
      )
    else XlsbFiles.write(wb, path).map(_ => XlsxWriter.WriteReport.empty)
