package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.util.Locale
import scala.collection.mutable
import scala.jdk.CollectionConverters.*
import scala.util.boundary, boundary.break
import scala.util.control.NonFatal
import scala.xml.{Elem, Node}
import cats.effect.Sync

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.cf.{CfRule, ConditionalFormat}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{
  ContentTypes,
  DefaultTheme,
  DocProps,
  Relationship,
  Relationships,
  WriterConfig,
  XlsxReader,
  XlsxWriter,
  XmlUtil
}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbExternalBook, XlsbFormulaTables, XlsbWriter}
import com.tjclp.xl.sheets.DataValidation
import com.tjclp.xl.workbooks.Workbook

/**
 * Convert a source-backed workbook while retaining compatible Office package parts. Strict
 * conversion is also used by ordinary writes to a different file format.
 */
object WorkbookConversion:
  enum Policy derives CanEqual:
    case Strict, AllowLoss

  final case class Loss(part: String, feature: String) derives CanEqual
  final case class Report(copiedParts: Vector[String], losses: Vector[Loss]) derives CanEqual

  /** Open a workbook and convert it to the format named by the destination suffix. */
  def convert[F[_]: Sync](
    source: Path,
    target: Path,
    policy: Policy = Policy.Strict,
    reader: XlsxReader.ReaderConfig = XlsxReader.ReaderConfig.default,
    writer: WriterConfig = WriterConfig.default
  ): F[XLResult[Report]] =
    Sync[F].blocking(
      WorkbookFile.read(source, reader).flatMap(r => writeSync(r.workbook, target, policy, writer))
    )

  def write[F[_]: Sync](
    wb: Workbook,
    target: Path,
    policy: Policy = Policy.Strict,
    config: WriterConfig = WriterConfig.default
  ): F[XLResult[Report]] =
    Sync[F].blocking(writeSync(wb, target, policy, config))

  private[io] def writeSync(
    wb: Workbook,
    target: Path,
    policy: Policy,
    config: WriterConfig
  ): XLResult[Report] =
    try
      wb.sourceContext
        .toRight(
          XLError.InvalidArgument("convert workbook", "a source-backed workbook is required")
        )
        .flatMap { ctx =>
          val filename = target.getFileName.toString.toLowerCase(Locale.ROOT)
          val binary = filename.endsWith(".xlsb")
          if !binary && !filename.endsWith(".xlsx") && !filename.endsWith(".xlsm") then
            Left(
              XLError
                .InvalidArgument("convert workbook", "output must end in .xlsx, .xlsm or .xlsb")
            )
          else if binary && config != WriterConfig.default then
            Left(
              XLError.UnsupportedCapability(
                "convert to XLSB",
                "custom XLSX writer settings",
                "Use the binary writer defaults."
              )
            )
          else
            // Stage edits using the source format's preservation writer. Drawing, chart and macro
            // relationship closures are then read from the *same revision* as the cells.
            val sourceBinary = ctx.xlsb.nonEmpty
            def transcode(): XLResult[Report] =
              val snapshot =
                Files.createTempFile("xl-convert-", if sourceBinary then ".xlsb" else ".xlsx")
              try
                val staged =
                  if sourceBinary then XlsbFiles.write(wb, snapshot)
                  else XlsxWriter.write(wb, snapshot)
                staged.flatMap { _ =>
                  val limits = ctx.xlsb
                    .map(s =>
                      XlsxReader.ReaderConfig(
                        maxCompressionRatio = s.maxCompressionRatio,
                        maxUncompressedSize = s.maxUncompressedSize,
                        maxEntryCount = s.maxEntryCount
                      )
                    )
                    .getOrElse(XlsxReader.ReaderConfig.permissive)
                  XlsbImport.withPackage(snapshot, limits) { source =>
                    new Conversion(source, sourceBinary, binary, filename.endsWith(".xlsm"), policy)
                      .run(wb, target, config)
                  }
                }
              finally Files.deleteIfExists(snapshot)
            if binary != sourceBinary then transcode()
            else
              val preserved =
                if binary then XlsbFiles.write(wb, target)
                else
                  XmlWorkbookFlavor
                    .write(wb, target, filename.endsWith(".xlsm"), config)
                    .map(_ => ())
              preserved match
                case Left(XLError.UnsupportedCapability("write XLSX", "VBA project", _))
                    if policy == Policy.AllowLoss =>
                  transcode()
                case result => result.map(_ => Report(Vector.empty, Vector.empty))
        }
    catch
      case NonFatal(e) =>
        Left(XLError.IOError(Option(e.getMessage).getOrElse(e.getClass.getSimpleName)))

  private final class Conversion(
    source: XlsbImport.Package,
    sourceBinary: Boolean,
    binary: Boolean,
    macroXml: Boolean,
    policy: Policy
  ):
    import ConversionPackage.*
    private val losses = mutable.LinkedHashSet.empty[Loss]
    private val consumed = mutable.Set("[Content_Types].xml", "_rels/.rels")
    private val vba = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
    private def loss(p: String, what: String): Unit = { losses += Loss(p, what); () }

    def run(wb: Workbook, target: Path, config: WriterConfig): XLResult[Report] = boundary:
      def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      def rels(owner: String): Relationships =
        val path = relsPath(owner)
        if Option(source.zip.getEntry(path)).isEmpty then Relationships.empty
        else { consumed += path; take(source.relationships(path)) }
      def dest(owner: String, r: Relationship): String = take(source.target(owner, r))
      val manifest = take(
        ContentTypes
          .fromXml(take(source.xmlPart("[Content_Types].xml")))
          .left
          .map(XLError.ParseError("[Content_Types].xml", _))
      )
      val rootRels = rels("")
      val main = dest(
        "",
        take(
          rootRels
            .findByType(XmlUtil.relTypeOfficeDocument)
            .toRight(XLError.InvalidWorkbook("no officeDocument relationship"))
        )
      )
      consumed += main
      take(ConversionAudit.parts(source, main, sourceBinary, sheet = false)).foreach(loss(main, _))
      val bookRels = rels(main)
      val destMain = if binary then "xl/workbook.bin" else "xl/workbook.xml"
      val macroDestination = binary || macroXml
      bookRels.findByType(XmlUtil.relTypeStyles).foreach { rel =>
        val sp = dest(main, rel)
        take(ConversionAudit.styles(source, sp, sourceBinary)).foreach(loss(sp, _))
      }
      val bookXml = Option.unless(sourceBinary)(take(source.xmlPart(main)))
      def id(n: Node) = n.attribute(XmlUtil.nsRelationships, "id").fold("")(_.text)
      val catalog = Option.when(sourceBinary)(take(source.catalog(model = true)))
      val tabs = catalog
        .map(_.worksheets.map((t, p) => t.name.value -> p))
        .getOrElse {
          (bookXml.toList
            .flatMap(_ \ "sheets" \ "sheet"))
            .flatMap { e =>
              bookRels
                .findById(id(e))
                .filter(_.`type` == XmlUtil.relTypeWorksheet)
                .map(r => (e \@ "name") -> dest(main, r))
            }
            .toVector
        }
        .toMap
      val sourceNames = catalog
        .map(_.tabs.map(_.tab.name.value))
        .getOrElse(bookXml.toList.flatMap(_ \ "sheets" \ "sheet").map(_ \@ "name").toVector)
      sourceNames.filterNot(tabs.contains).foreach(n => loss(main, s"non-worksheet tab '$n'"))
      val externalIds = catalog
        .map(_.book.tables.suppliers.collect { case XlsbFormulaTables.Supplier.External(rid) =>
          rid
        })
        .getOrElse(
          bookXml.toList.flatMap(_ \ "externalReferences" \ "externalReference").map(id).toVector
        )
      val externals = externalIds.zipWithIndex.flatMap { (rid, index) =>
        bookRels.findById(rid).map(r => dest(main, r)) match
          case None => loss(main, s"missing external workbook $rid"); None
          case Some(part) =>
            consumed += part
            val parsed =
              if sourceBinary then XlsbExternalBook.fromBinary(part, take(source.part(part)))
              else XlsbExternalBook.fromXml(part, take(source.xmlPart(part)))
            parsed match
              case Left(e) => loss(part, e.message); None
              case Right(b) =>
                b.unknown.foreach(loss(part, _))
                val er = rels(part)
                if !er.findById(b.id).exists(_.targetMode.contains("External")) then
                  loss(part, "external workbook relationship is missing or internal")
                Some((index + 1, b, er))
      }
      val donors = mutable.Map.empty[String, String]
      val legacy = mutable.Map.empty[String, String]
      val assets = mutable.ArrayBuffer.empty[(String, String, String)]
      val knownBook = Set(
        XmlUtil.relTypeWorksheet,
        XmlUtil.relTypeStyles,
        XmlUtil.relTypeSharedStrings,
        XmlUtil.relTypeCalcChain,
        XmlUtil.relTypeSheetMetadata,
        XmlUtil.relTypeExternalLink
      )
      val knownSheet = Set(
        XmlUtil.relTypeComments,
        XmlUtil.relTypeTable,
        XmlUtil.relTypeHyperlink,
        XmlUtil.relTypeVmlDrawing,
        "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex"
      )
      rootRels.relationships.filterNot(_.`type` == XmlUtil.relTypeOfficeDocument).foreach { r =>
        val tail = r.`type`.split('/').lastOption.getOrElse("")
        if Set("core-properties", "extended-properties", "custom-properties", "ui/extensibility")(
            tail
          ) || r.`type`.endsWith("/ui/extensibility")
        then assets += (("", r.`type`, dest("", r)))
        else loss("_rels/.rels", s"root relationship ${r.`type`}")
      }
      bookRels.relationships.foreach { r =>
        if r.`type` == XmlUtil.relTypeTheme || r.`type`.endsWith(
            "/customXml"
          ) || (r.`type` == vba && macroDestination)
        then assets += ((destMain, r.`type`, dest(main, r)))
        else if r.`type` == vba then
          loss(dest(main, r), "VBA project requires an .xlsm or .xlsb destination")
        else if knownBook(r.`type`) then consumed += dest(main, r)
        else loss(main, s"workbook relationship ${r.`type`}")
      }
      tabs.toVector.sortBy(_._1).foreach { (name, sheet) =>
        consumed += sheet
        take(ConversionAudit.parts(source, sheet, sourceBinary, sheet = true))
          .foreach(loss(sheet, _))
        rels(sheet).relationships.foreach { r =>
          if r.`type` == XmlUtil.relTypeDrawing then donors.update(name, dest(sheet, r))
          else if r.`type` == XmlUtil.relTypeVmlDrawing then legacy.update(name, dest(sheet, r))
          else if r.`type` == XmlUtil.relTypeHyperlink && r.targetMode.contains("External") then ()
          else if knownSheet(r.`type`) then consumed += dest(sheet, r)
          else if r.`type` == XmlUtil.relTypeHyperlink then ()
          else loss(sheet, s"worksheet relationship ${r.`type`}")
        }
      }
      val fresh = wb.copy(
        sourceContext = None,
        sheets = wb.sheets.map { s =>
          val stripped =
            if donors.contains(s.name.value) then s.copy(drawings = Vector.empty) else s
          val withCells = s.cells.iterator.foldLeft(stripped.cells) { (cells, c) =>
            c.value match
              case CellValue.Formula(_, cache, d: FormulaKind.DataTable)
                  if binary && (d.ref.rowStart.index0 == 0 || d.ref.colStart.index0 == 0) =>
                loss(
                  s.name.value + "!" + c.toA1,
                  "BIFF12 data tables require an input row above and an input column to the left"
                )
                cells.updated(c.copy(value = cache.getOrElse(CellValue.Empty)))
              case CellValue.Formula(_, v, o: FormulaKind.OpaqueBinary) if !binary =>
                loss(s.name.value + "!" + c.toA1, s"untranslated BIFF12 formula: ${o.reason}")
                cells.updated(c.copy(value = v.getOrElse(CellValue.Empty)))
              case _ => cells
          }
          if !binary then stripped.copy(cells = withCells)
          else
            val cf = stripped.conditionalFormats.flatMap {
              case c: ConditionalFormat.Rules =>
                val rules = c.rules.filter {
                  case _: CfRule.Preserved =>
                    loss(s.name.value, "opaque OOXML conditional formatting rule"); false
                  case _ => true
                }
                Option.when(rules.nonEmpty)(c.copy(rules = rules))
              case _ => loss(s.name.value, "opaque OOXML conditional formatting"); None
            }
            val dv = stripped.dataValidations.filter {
              case _: DataValidation.Preserved =>
                loss(s.name.value, "opaque OOXML data validation"); false
              case _ => true
            }
            stripped.copy(cells = withCells, conditionalFormats = cf, dataValidations = dv)
        }
      )
      val raw =
        if binary then
          take(
            XlsbWriter.parts(
              fresh,
              externalBooks = externals.map { (n, b, _) => s"rIdExternal$n" -> b.tabs }
            )
          )
        else ConversionPackage.unzip(take(XlsxWriter.writeToBytes(fresh, config)))
      val out = take(ConversionPackage.from(raw))
      val destExt = if binary then "bin" else "xml"
      externals.foreach { (n, _, _) =>
        val p = s"xl/externalLinks/externalLink$n.$destExt"
        out.reserve(p)
        out.reserve(relsPath(p))
      }
      if macroXml then out.contentType(destMain, XmlWorkbookFlavor.macroType)
      assets.foreach { (owner, kind, srcPart) =>
        val existing = take(out.relations(owner)).findByType(kind)
        val replace = existing.map(r =>
          Path.of(parent(owner)).resolve(r.target).normalize().toString.replace('\\', '/')
        )
        val moved = take(out.transfer(source, manifest, srcPart, replace))
        if existing.isEmpty then take(out.attach(owner, kind, moved))
      }
      fresh.sheets.zipWithIndex.foreach { (s, i) =>
        donors.get(s.name.value).foreach { srcPart =>
          val moved = take(out.transfer(source, manifest, srcPart))
          val owner = s"xl/worksheets/sheet${i + 1}.$destExt"
          val rid = take(out.attach(owner, XmlUtil.relTypeDrawing, moved))
          take(out.addDrawing(owner, rid, binary))
        }
      }
      def copyCode(src: String, dst: String, sheet: Boolean): Unit =
        val name =
          if sourceBinary then
            take(
              Biff12.fold(
                src,
                take(source.part(src)),
                if sheet then 129 else 131,
                if sheet then 130 else 132,
                Option.empty[String]
              ) { (found, r) =>
                if r.kind == (if sheet then 147 else 153) then
                  r.string(if sheet then 19 else 8, 32767).map(s => Option.when(s.nonEmpty)(s))
                else Right(found)
              }
            )
          else
            (take(source.xmlPart(src)) \ (if sheet then "sheetPr" else "workbookPr")).headOption
              .flatMap(_.attribute("codeName"))
              .map(_.text)
              .filter(_.nonEmpty)
        name.foreach(n => take(out.setCodeName(dst, binary, sheet, n)))
      copyCode(main, destMain, false)
      fresh.sheets.zipWithIndex.foreach { (s, i) =>
        val owner = s"xl/worksheets/sheet${i + 1}.$destExt"
        tabs.get(s.name.value).foreach(copyCode(_, owner, true))
        legacy.get(s.name.value).foreach { src =>
          val exists = take(out.relations(owner)).findByType(XmlUtil.relTypeVmlDrawing)
          val replacement = exists.map(r =>
            Path.of(parent(owner)).resolve(r.target).normalize().toString.replace('\\', '/')
          )
          val moved = take(out.transfer(source, manifest, src, replacement))
          if exists.isEmpty then
            val rid = take(out.attach(owner, XmlUtil.relTypeVmlDrawing, moved))
            take(out.addDrawing(owner, rid, binary, legacy = true))
        }
      }
      val referenceIds = externals.map { (n, b, er) =>
        val part = s"xl/externalLinks/externalLink$n.$destExt"
        val typ =
          if binary then "application/vnd.ms-excel.externalLink"
          else "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
        out.add(part, if binary then take(b.binary) else xmlBytes(b.xml), typ)
        out.add(relsPath(part), xmlBytes(er.toXml), XmlUtil.ctRelationships)
        take(out.attach(destMain, XmlUtil.relTypeExternalLink, part, Some(s"rIdExternal$n")))
      }
      if !binary && referenceIds.nonEmpty then
        take(out.editXml(destMain) { root =>
          val wrapper = <externalReferences>{
            referenceIds.map(r => relatedElem("externalReference", r, root))
          }</externalReferences>
          insert(
            root,
            wrapper,
            Set("definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "extLst")
          )
        })
      source.zip.entries().asScala.filterNot(_.isDirectory).foreach { entry =>
        val name = entry.getName
        if !consumed(name) && !out.wasTransferred(name) then
          loss(name, "unmapped source package part")
      }
      val report = Report(out.copied, losses.toVector)
      if policy == Policy.Strict && report.losses.nonEmpty then
        Left(
          XLError.UnsupportedCapability(
            "convert workbook",
            report.losses.map(l => s"${l.part} (${l.feature})").mkString(", "),
            "Use WorkbookConversion.write with Policy.AllowLoss to receive the omitted features."
          )
        )
      else out.write(target, config.compression).map(_ => report)
