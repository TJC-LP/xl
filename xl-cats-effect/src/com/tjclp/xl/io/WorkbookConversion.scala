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
import com.tjclp.xl.cells.{CellError, CellValue, FormulaKind}
import com.tjclp.xl.cf.{CfRule, ConditionalFormat}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{
  ContentTypes,
  DefaultTheme,
  DocProps,
  OoxmlWorkbook,
  PreservedSheetKind,
  SheetKinds,
  Relationship,
  Relationships,
  WriterConfig,
  XlsxReader,
  XlsxWriter,
  XmlUtil
}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbExternalBook, XlsbFormulaTables, XlsbWriter}
import com.tjclp.xl.sheets.{DataValidation, Sheet}
import com.tjclp.xl.ooxml.xlsb.{
  XlsbChartSheet,
  XlsbProtection,
  XlsbPageSetup,
  XlsbSheetHints,
  XlsbNamedStyles
}
import com.tjclp.xl.ooxml.xlsb.{XlsbConnections, XlsbCalculation, XlsbFormula}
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
    Sync[F].blocking {
      if writer == WriterConfig.default && WorkbookFile.binaryDestination(target) && WorkbookFile
          .binary(source, reader)
      then copyBinary(source, target, reader)
      else
        WorkbookFile
          .read(source, reader)
          .flatMap(r => writeSync(r.workbook, target, policy, writer))
    }

  /**
   * Identity conversion operates on a validated snapshot; no cell or style graph needs building.
   */
  private[xl] def copyBinary(
    source: Path,
    target: Path,
    reader: XlsxReader.ReaderConfig
  ): XLResult[Report] =
    XlsbFiles
      .atomicWrite(target) { staged =>
        Files.copy(source, staged, java.nio.file.StandardCopyOption.REPLACE_EXISTING)
        XlsbImport.withPackage(staged, reader) { pkg =>
          pkg.catalog(model = false).flatMap { _ =>
            val sink = java.io.OutputStream.nullOutputStream()
            pkg.zip.entries().asScala.filterNot(_.isDirectory).foldLeft[XLResult[Unit]](Right(())) {
              (status, e) =>
                status.flatMap(_ =>
                  pkg.openPart(e.getName).flatMap { in =>
                    scala.util.Using.resource(in) { raw =>
                      val crc = new java.util.zip.CRC32()
                      val n = new java.util.zip.CheckedInputStream(raw, crc).transferTo(sink)
                      Either.cond(
                        n == e.getSize && crc.getValue == e.getCrc,
                        (),
                        XLError.ParseError(e.getName, "ZIP size or CRC mismatch")
                      )
                    }
                  }
                )
            }
          }
        }
      }
      .map(_ => Report(Vector.empty, Vector.empty))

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
                case Left(
                      XLError.UnsupportedCapability(
                        "write XLSX",
                        "VBA project" | "Excel 4.0 macro sheets",
                        _
                      )
                    ) if policy == Policy.AllowLoss =>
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
        if source.entry(path).isEmpty then Relationships.empty
        else { consumed += source.physicalName(path); take(source.relationships(path)) }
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
      val slicerIds = mutable.Map.empty[String, Vector[com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs.Ref]]
      val slicerOwners = mutable.Set.empty[String]
      val sortedSheets = mutable.Set.empty[String]
      val validationSheets = mutable.Set.empty[String]
      take(
        ConversionAudit.parts(
          source,
          main,
          sourceBinary,
          sheet = false,
          registerSlicers = ids => slicerIds.update(main, ids)
        )
      ).foreach(loss(main, _))
      val bookRels = rels(main)
      val destMain = if binary then "xl/workbook.bin" else "xl/workbook.xml"
      val macroDestination = binary || macroXml
      val bookXml = Option.unless(sourceBinary)(take(source.xmlPart(main)))
      def id(n: Node) = n.attribute(XmlUtil.nsRelationships, "id").fold("")(_.text)
      val catalog = Option.when(sourceBinary)(take(source.catalog(model = true)))
      val ordinary = catalog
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
      val states = catalog
        .map(_.tabs.map(t => t.tab.name.value -> t.tab.visibility))
        .getOrElse(
          bookXml.toList
            .flatMap(_ \ "sheets" \ "sheet")
            .map(n => (n \@ "name") -> n.attribute("state").map(_.text).filterNot(_ == "visible"))
            .toVector
        )
        .toMap
      val preservedGrid = catalog
        .map(
          _.tabs.flatMap(t =>
            for
              k <- t.kind if k.isMacro || k == PreservedSheetKind.Dialog
              path <- t.path
              rel <- bookRels.findById(t.tab.relId)
            yield ConversionGridTabs.Tab(t.tab.name.value, t.tab.relId, path, k, rel.`type`)
          )
        )
        .getOrElse {
          bookXml.toList
            .flatMap(_ \ "sheets" \ "sheet")
            .flatMap(e =>
              for
                rel <- bookRels.findById(id(e))
                k <- SheetKinds.preservedKind(rel.`type`)
                if k.isMacro || k == PreservedSheetKind.Dialog
              yield ConversionGridTabs.Tab(e \@ "name", rel.id, dest(main, rel), k, rel.`type`)
            )
            .toVector
        }
      val nonGrid = preservedGrid.filter { t =>
        if t.kind.isMacro && !macroDestination then
          loss(t.path, "Excel 4.0 macro sheets require an .xlsm or .xlsb destination")
          false
        else true
      }
      val extraSheets =
        take(ConversionGridTabs.project(source, manifest, main, bookRels, sourceBinary, nonGrid))
      val tabs = ordinary ++ nonGrid.map(t => t.name -> t.path)
      val chartPaths = catalog
        .map(_.tabs.collect {
          case t if t.kind.contains(PreservedSheetKind.Chart) && t.path.isDefined =>
            t.tab.name.value -> t.path.getOrElse("")
        })
        .getOrElse(
          bookXml.toList
            .flatMap(_ \ "sheets" \ "sheet")
            .flatMap(n =>
              bookRels
                .findById(id(n))
                .filter(_.`type` == XmlUtil.relTypeChartsheet)
                .map(r => (n \@ "name") -> dest(main, r))
            )
            .toVector
        )
        .toMap
      val chartXml = chartPaths.map { (name, path) =>
        consumed += path
        val node = if sourceBinary then
          val projection = take(XlsbChartSheet.fromBinary(path, take(source.part(path))))
          projection.unknown.foreach(loss(path, _))
          projection.xml
        else
          val node = take(source.xmlPart(path))
          XlsbChartSheet.unknownXml(node).foreach(loss(path, _))
          node
        name -> node
      }
      sourceNames
        .filterNot(n => tabs.contains(n) || chartPaths.contains(n))
        .foreach(n => loss(main, s"non-worksheet tab '$n'"))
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
                if b.dde.isEmpty && !er.findById(b.id).exists(_.targetMode.contains("External"))
                then loss(part, "external workbook relationship is missing or internal")
                Some((index + 1, b, er))
      }
      val donors = mutable.Map.empty[String, String]
      val legacy = mutable.Map.empty[String, String]
      val assets = mutable.ArrayBuffer.empty[(String, String, String)]
      val connectionsType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections"
      val connectionParts = bookRels.findAllByType(connectionsType).toVector
      if connectionParts.size > 1 then
        break(Left(XLError.InvalidWorkbook("multiple connections parts")))
      val connectionPlans = connectionParts.flatMap { rel =>
        val path = dest(main, rel); consumed += path
        val sidecars = rels(path)
        if sidecars.relationships.nonEmpty then {
          loss(path, "external connections with provider-specific relationships"); None
        } else
          val plan: XLResult[Either[Array[Byte], Elem]] =
            if sourceBinary == binary then source.part(path).map(Left(_))
            else if sourceBinary then
              val ctx = catalog.fold(XlsbFormula.Context())(c =>
                c.book.tables.context(c.book.tabs, -1, take(source.externalTabs(c)))
              )
              XlsbConnections.fromBinary(path, take(source.part(path)), ctx).map(Right(_))
            else source.xmlPart(path).map(Right(_))
          plan match
            case Right(p) => Some(path -> p)
            case Left(e) => loss(path, e.message); None
      }
      val knownBook = Set(
        com.tjclp.xl.ooxml.ThreadedCommentsXml.peopleRel,
        com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs.cacheRel,
        ConversionPivots.cacheType,
        connectionsType,
        XmlUtil.relTypeDialogsheet,
        XmlUtil.relTypeMacrosheet,
        SheetKinds.relTypeIntlMacrosheet,
        XmlUtil.relTypeChartsheet,
        XmlUtil.relTypeWorksheet,
        XmlUtil.relTypeStyles,
        XmlUtil.relTypeSharedStrings,
        XmlUtil.relTypeCalcChain,
        XmlUtil.relTypeSheetMetadata,
        XmlUtil.relTypeExternalLink
      )
      val printer =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings"
      val knownSheet = Set(
        com.tjclp.xl.ooxml.ThreadedCommentsXml.threadRel,
        com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs.viewRel,
        printer,
        ConversionQueries.typ,
        ConversionPivots.tableType,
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
          ) || r.`type`.endsWith("/ui/extensibility") || (r.targetMode.forall(_ == "Internal") &&
            Set(
              "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail",
              "http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes",
              "http://schemas.microsoft.com/office/2020/02/relationships/classificationlabels"
            ).contains(r.`type`))
        then assets += (("", r.`type`, dest("", r)))
        else loss("_rels/.rels", s"root relationship ${r.`type`}")
      }
      bookRels.relationships.foreach { r =>
        if r.`type` == com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs.cacheRel then slicerOwners += main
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
        take(
          ConversionAudit.parts(
            source,
            sheet,
            sourceBinary,
            sheet = true,
            registerSlicers = ids => slicerIds.update(sheet, ids),
            registerSort = () => { sortedSheets += sheet; () },
            registerValidations = () => { validationSheets += sheet; () }
          )
        )
          .foreach(loss(sheet, _))
        rels(sheet).relationships.foreach { r =>
          if r.`type` == com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs.viewRel then slicerOwners += sheet
          if r.`type` == XmlUtil.relTypeDrawing then donors.update(name, dest(sheet, r))
          else if r.`type` == XmlUtil.relTypeVmlDrawing then legacy.update(name, dest(sheet, r))
          else if r.`type` == XmlUtil.relTypeHyperlink && r.targetMode.contains("External") then ()
          else if r.`type` == com.tjclp.xl.ooxml.xlsb.XlsbSheetSettings.customPropertyRel then
            () // transferred with its BrtBigName declaration
          else if knownSheet(r.`type`) then consumed += dest(sheet, r)
          else if r.`type` == XmlUtil.relTypeHyperlink then ()
          else loss(sheet, s"worksheet relationship ${r.`type`}")
        }
      }
      val omittedTabs = new ConversionGridTabs.RemovedTabs(
        sourceNames,
        preservedGrid.iterator.filter(t => t.kind.isMacro && !macroDestination).map(_.name).toSet
      )
      def portableRuby(
        at: String,
        t: com.tjclp.xl.richtext.RichText
      ): com.tjclp.xl.richtext.RichText =
        t.phonetics.fold(t) { p =>
          val (portable, issues) =
            if binary then p.forBinary
            else com.tjclp.xl.ooxml.PhoneticXml.forXml(p, t.toPlainText.length)
          issues.foreach(why => loss(at, why))
          if issues.nonEmpty then t.withPhonetics(portable) else t
        }
      val grids = wb.copy(
        sourceContext = None,
        sheets = (wb.sheets ++ nonGrid.flatMap(t => extraSheets.get(t.name))).map { s =>
          val gridded =
            if donors.contains(s.name.value) then s.copy(drawings = Vector.empty) else s
          val stripped =
            if gridded.comments.valuesIterator.exists(_.text.phonetics.isDefined) then
              gridded.copy(comments =
                gridded.comments.map((r, c) =>
                  r -> c.copy(text = portableRuby(s.name.value + "!" + r.toA1 + " note", c.text))
                )
              )
            else gridded
          val withCells = s.cells.iterator.foldLeft(stripped.cells) { (cells, c) =>
            val location = s.name.value + "!" + c.toA1
            def numeric(value: CellValue, cache: Boolean = false): CellValue = value match
              case CellValue.Number(n) if binary =>
                val projection = take(com.tjclp.xl.ooxml.xlsb.XlsbNumber.nearest(n, location))
                projection.absoluteError.foreach { delta =>
                  val field = if cache then "formula cache" else "numeric cell"
                  val amount = delta.round(java.math.MathContext.DECIMAL64).toString
                  loss(
                    location,
                    s"$field rounded to nearest binary64 (absolute error $amount, at most half an ULP)"
                  )
                }
                if n == projection.decimal then value else CellValue.Number(projection.decimal)
              case v => v
            val converted = c.value match
              case f: CellValue.Formula =>
                f.cachedValue.fold[CellValue](f) { v =>
                  val next = numeric(v, true)
                  if next == v then f else f.copy(cachedValue = Some(next))
                }
              case value => numeric(value)
            converted match
              case CellValue.Formula(expression, cache, _)
                  if omittedTabs.referencedBy(expression) =>
                val replacement = cache.getOrElse(CellValue.Error(CellError.Ref))
                loss(s.name.value + "!" + c.toA1, "formula refers to an omitted macro tab")
                cells.updated(c.copy(value = replacement))
              case CellValue.RichText(rt) if rt.phonetics.isDefined =>
                val t = portableRuby(s.name.value + "!" + c.toA1, rt)
                if t eq rt then cells else cells.updated(c.copy(value = CellValue.RichText(t)))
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
              case _ =>
                if converted == c.value then cells else cells.updated(c.copy(value = converted))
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
      val gridByName = grids.sheets.map(s => s.name.value -> s).toMap
      val orderedSheets = sourceNames.flatMap(n =>
        gridByName.get(n).orElse(chartPaths.get(n).map(_ => Sheet(SheetName.unsafe(n))))
      )
      val destIndices = orderedSheets.zipWithIndex.map((s, i) => s.name.value -> i).toMap
      // The typed Workbook indexes worksheets only. The staged source still holds every
      // scoped name, including names scoped to a chart tab. Remap through physical identities.
      val physicalNames = catalog
        .map { c =>
          take(
            c.book.tables
              .definitions(c.book.tabs, take(source.externalTabs(c)), take(source.tableCatalog(c)))
          )
        }
        .getOrElse(
          OoxmlWorkbook.parseDefinedNames(
            bookXml.flatMap(e => (e \ "definedNames").collectFirst { case n: Elem => n })
          )
        )
      val names = physicalNames.flatMap { original =>
        val n =
          if !macroDestination && (original.xlm || original.vbProcedure) then
            loss(main, s"macro procedure name '${original.name}' replaced with #REF!")
            original.copy(
              formula = "#REF!",
              function = false,
              xlm = false,
              vbProcedure = false,
              shortcutKey = None,
              functionGroupId = None
            )
          else if omittedTabs.referencedBy(original.formula) then
            loss(main, s"defined name '${original.name}' refers to an omitted macro tab")
            original.copy(formula = "#REF!")
          else original
        n.localSheetId match
          case None => Some(n)
          case Some(slot) =>
            sourceNames.lift(slot).flatMap(destIndices.get) match
              case Some(i) => Some(n.copy(localSheetId = Some(i)))
              case None => loss(main, s"defined name '${n.name}' is scoped to an omitted tab"); None
      }
      val sourceActive = catalog
        .map(_.book.activeTab)
        .orElse(
          bookXml.flatMap(x =>
            (x \ "bookViews" \ "workbookView").headOption
              .flatMap(n => (n \@ "activeTab").toIntOption)
          )
        )
        .getOrElse(0)
      val active = sourceNames
        .lift(sourceActive)
        .flatMap(destIndices.get)
        .getOrElse(
          grids.sheets
            .lift(grids.activeSheetIndex)
            .flatMap(s => destIndices.get(s.name.value))
            .getOrElse(0)
        )
      val chartStates = (chartPaths.keysIterator ++ nonGrid.iterator.map(_.name))
        .flatMap(n => states.get(n).filter(_.nonEmpty).map(SheetName.unsafe(n) -> _))
        .toMap
      val fresh = grids.copy(
        sheets = orderedSheets,
        activeSheetIndex = active,
        metadata = grids.metadata
          .copy(definedNames = names, sheetStates = grids.metadata.sheetStates ++ chartStates)
      )
      val noteParts = fresh.sheets.zipWithIndex.flatMap { (s, i) =>
        tabs.get(s.name.value).flatMap { owner =>
          rels(owner).findByType(XmlUtil.relTypeComments).map(r => i -> dest(owner, r))
        }
      }
      val originalNotes = take(ConversionNotes.read(source, catalog, noteParts, loss))
      val rubyNotes =
        originalNotes.valuesIterator.exists(_.comments.exists(_.text.phonetics.isDefined))
      val noteFonts =
        if sourceBinary || !rubyNotes then None
        else
          bookRels.findByType(XmlUtil.relTypeStyles).map { rel =>
            val path = dest(main, rel)
            take(
              com.tjclp.xl.ooxml.style.WorkbookStyles
                .fromXml(take(source.xmlPart(path)))
                .left
                .map(XLError.ParseError(path, _))
            )
          }
      val storedNotes =
        if !rubyNotes then originalNotes
        else
          originalNotes.map { (index, notes) =>
            val sheetName = fresh.sheets.lift(index).fold(index.toString)(_.name.value)
            index -> notes.copy(comments =
              notes.comments.map(n =>
                n.copy(text =
                  portableRuby(
                    sheetName + "!" + n.ref.toA1 + " note",
                    noteFonts.fold(n.text)(st => com.tjclp.xl.ooxml.PhoneticXml.resolve(n.text, st))
                  )
                )
              )
            )
          }
      val hasQueryFormulas = connectionPlans.exists { (_, plan) =>
        plan.toOption.exists(xml => (xml \\ "parameter").exists(e => e.attribute("cell").isDefined))
      }
      val externalBooks = externals.map { (n, b, _) => s"rIdExternal$n" -> b.tabs }
      val externalDefinitions = externals.map((n, b, _) => n -> b.symbols).toMap
      val validationCodec = com.tjclp.xl.ooxml.xlsb.XlsbValidation14
      lazy val sourceTables = take(source.tableCatalog(take(source.catalog(model = true))))
      lazy val sourceExternal =
        catalog.fold(Map.empty[String, Vector[String]])(c => take(source.externalTabs(c)))
      val validationGroups = tabs.toVector
        .sortBy(_._1)
        .collect {
          case (name, path) if validationSheets(path) =>
            val result = catalog match
              case Some(c) =>
                c.worksheets
                  .find(_._2 == path)
                  .toRight(XLError.ParseError(path, "missing validation worksheet"))
                  .flatMap { (tab, _) =>
                    source
                      .part(path)
                      .flatMap(b =>
                        validationCodec.fromBinary(
                          path,
                          b,
                          c.book
                            .context(tab, sourceExternal)
                            .copy(tables = sourceTables, currentSheet = Some(name))
                        )
                      )
                  }
              case None =>
                source
                  .xmlPart(path)
                  .flatMap(root =>
                    (root \ "extLst" \ "ext").collect {
                      case e: Elem if validationCodec.matches(e) => e
                    }.toVector match
                      case Vector(ext) => validationCodec.fromXml(path, ext)
                      case _ =>
                        Left(
                          XLError.ParseError(path, "expected one extended validation collection")
                        )
                  )
            result match
              case Right(group) => Some(name -> group)
              case Left(e) => loss(path, e.message); None
        }
        .flatten
      val validationCalculation = Option.when(binary && validationGroups.nonEmpty) {
        val symbols = validationGroups
          .flatMap((_, g) =>
            g.rules.flatMap(_.formulas.flatMap(com.tjclp.xl.ooxml.xlsb.XlsbCalculation.symbols))
          )
          .distinct
        new com.tjclp.xl.ooxml.xlsb.XlsbCalculation(
          fresh,
          true,
          symbols,
          externalBooks,
          externalDefinitions
        )
      }
      val raw =
        if binary then
          val rich =
            take(com.tjclp.xl.ooxml.xlsb.XlsbRunFonts.of(fresh, storedNotes, auditEmptyRuns = true))
          rich.losses.foreach((at, why) => loss(at, why))
          take(
            XlsbWriter.parts(
              fresh,
              externalBooks = externalBooks,
              packageHasFormulas = hasQueryFormulas,
              runFonts = Some(rich),
              storedNotes = storedNotes,
              externalDefinitions = externalDefinitions,
              conversionStyleMapping = true,
              preparedCalculation = validationCalculation
            )
          )
        else ConversionPackage.unzip(take(XlsxWriter.writeToBytes(fresh, config)))
      val out = take(ConversionPackage.from(raw))
      val styleMap =
        if sourceBinary == binary then None
        else
          bookRels.findByType(XmlUtil.relTypeStyles).flatMap { rel =>
            val stylePath = dest(main, rel)
            take(out.relations(destMain)).findByType(XmlUtil.relTypeStyles) match
              case None => loss(stylePath, "destination did not emit a style table"); None
              case Some(destination) =>
                val destPath = Path
                  .of(parent(destMain))
                  .resolve(destination.target)
                  .normalize()
                  .toString
                  .replace('\\', '/')
                  .stripPrefix("/")
                val overlay = take(
                  XlsbNamedStyles.transcode(
                    stylePath,
                    take(source.part(stylePath)),
                    sourceBinary,
                    take(out.bytes(destPath))
                  )
                )
                overlay.losses.foreach(loss(stylePath, _))
                out.add(
                  destPath,
                  overlay.bytes,
                  if binary then "application/vnd.ms-excel.styles" else XmlUtil.ctStyles
                )
                Some(overlay)
          }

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
      if !binary then
        val notesForXml = if styleMap.isEmpty && rubyNotes then
          val ids = com.tjclp.xl.ooxml.PhoneticXml
            .bind(fresh, com.tjclp.xl.ooxml.style.StyleIndex.fromWorkbook(fresh)._1)
          storedNotes.map((i, notes) =>
            i -> notes.copy(comments = notes.comments.map(n => n.copy(text = ids.text(n.text))))
          )
        else storedNotes
        take(ConversionNotes.writeXml(out, notesForXml, styleMap.map(_.fontForSource)))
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
                  // Beta 2 predates the two four-byte synchronized scrolling coordinates in WsProp.
                  val offset =
                    if !sheet then 8 else if catalog.exists(_.book.legacyBeta2) then 11 else 19
                  r.string(offset, 32767).map(s => Option.when(s.nonEmpty)(s))
                else Right(found)
              }
            )
          else
            (take(source.xmlPart(src)) \ (if sheet then "sheetPr" else "workbookPr")).headOption
              .flatMap(_.attribute("codeName"))
              .map(_.text)
              .filter(_.nonEmpty)
        name.foreach(n => take(out.setCodeName(dst, binary, sheet, n)))
      val bookExtensions =
        if sourceBinary then
          take(com.tjclp.xl.ooxml.xlsb.XlsbBookExtensions.fromBinary(main, take(source.part(main))))
        else take(com.tjclp.xl.ooxml.xlsb.XlsbBookExtensions.fromXml(take(source.xmlPart(main))))
      if binary then
        take(
          out.editBinary(destMain)(b =>
            com.tjclp.xl.ooxml.xlsb.XlsbBookExtensions.toBinary(destMain, b, bookExtensions)
          )
        )
      else
        take(
          out.editXml(destMain)(root =>
            com.tjclp.xl.ooxml.xlsb.XlsbBookExtensions.toXml(root, bookExtensions)
          )
        )
      val metricParts = fresh.sheets.zipWithIndex.flatMap { (s, i) =>
        tabs.get(s.name.value).map(p => p -> s"xl/worksheets/sheet${i + 1}.$destExt")
      }
      metricParts.foreach { (from, to) =>
        val codec = com.tjclp.xl.ooxml.xlsb.XlsbSheetSettings
        val originalSettings =
          if sourceBinary then
            val (values, errors) = take(codec.fromBinaryWithLosses(from, take(source.part(from))))
            errors.foreach(e => loss(from, e.message))
            values
          else take(codec.fromXml(from, take(source.xmlPart(from))))
        val properties = originalSettings.properties.flatMap { prop =>
          val copied = for
            rel <- rels(from)
              .findById(prop.rid)
              .filter(_.`type` == codec.customPropertyRel)
              .toRight(
                XLError.ParseError(from, s"missing custom property relationship ${prop.rid}")
              )
            path <- source.target(from, rel)
            moved <- out.transfer(source, manifest, path)
          yield moved
          copied match
            case Right(moved) =>
              Some(
                prop.copy(rid =
                  take(out.attach(to, codec.customPropertyRel, moved, Some(prop.rid)))
                )
              )
            case Left(e: XLError.SecurityError) => break(Left(e))
            case Left(e) =>
              loss(from, s"custom property '${prop.name}' (${prop.rid}): ${e.message}")
              None
        }
        val settings = originalSettings.copy(properties = properties)
        if settings != codec.Values() then
          if binary then take(out.editBinary(to)(bytes => codec.toBinary(to, bytes, settings)))
          else take(out.editXml(to)(codec.toXml(_, settings)))
      }
      validationGroups.foreach { (name, g) =>
        val n = destIndices(name)
        val target = s"xl/worksheets/sheet${n + 1}.$destExt"
        validationCalculation match
          case Some(calc) =>
            out.editBinary(target)(
              validationCodec.toBinary(target, _, g, calc.context(Some(n)))
            ) match
              case Left(e) => loss(target, e.message)
              case Right(()) => ()
          case None => take(out.editXml(target)(validationCodec.toXml(_, g)))
      }
      take(ThreadedCommentParts.project(source, out, manifest, main, destMain, metricParts, loss))
      val dialogs = nonGrid.filter(_.dialog).map(_.path).toSet
      take(
        ConversionFontMetrics(
          source,
          sourceBinary,
          out,
          binary,
          bookRels.findByType(XmlUtil.relTypeStyles).map(dest(main, _)),
          metricParts,
          dialogs,
          loss
        )
      )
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
      def copyProtection(src: String, dst: String, owner: XlsbProtection.Owner): Unit =
        val elem =
          if sourceBinary then take(XlsbProtection.fromPart(src, take(source.part(src)), owner))
          else
            (take(source.xmlPart(src)) \ owner.tag).collectFirst {
              case e: Elem if e.attributes.nonEmpty => e
            }
        elem.foreach(e => take(out.setProtection(dst, binary, owner, e)))
      def copyHint(src: String, dst: String, sheet: Boolean): Unit =
        val tag = if sheet then "phoneticPr" else "smartTagPr"
        val hint =
          if sourceBinary then take(XlsbSheetHints.read(src, take(source.part(src)), sheet))
          else (take(source.xmlPart(src)) \ tag).collectFirst { case e: Elem => e }
        hint.foreach { e =>
          if sheet then
            val original = e.attribute("fontId").map(_.text).getOrElse("0")
            val mapped = original.toIntOption.flatMap(i =>
              styleMap.fold(Option.when(i == 0)(0))(_.fontForSource.get(i))
            )
            mapped match
              case Some(id) =>
                take(
                  out.setHint(
                    dst,
                    binary,
                    true,
                    e % new scala.xml.UnprefixedAttribute("fontId", id.toString, scala.xml.Null)
                  )
                )
              case None => loss(src, "unmapped phonetic default font " + original)
          else take(out.setHint(dst, binary, false, e))
        }
      copyHint(main, destMain, false)
      copyProtection(main, destMain, XlsbProtection.Owner.Book)
      val sortPalette = new ConversionStylePalette(
        source,
        out,
        main,
        destMain,
        bookRels,
        sourceBinary,
        binary,
        styleMap.fold(Map.empty[Int, Int])(_.numFmtForSource)
      )
      tabs.foreach { (name, p) =>
        val dst = s"xl/worksheets/sheet${destIndices(name) + 1}.$destExt"
        if sortedSheets(p) then
          val sort = com.tjclp.xl.ooxml.xlsb.XlsbSortState
          val state =
            if sourceBinary then source.part(p).flatMap(sort.fromBinary(p, _))
            else
              source.xmlPart(p).flatMap { root =>
                ((root \ "sortState") ++ (root \ "autoFilter" \ "sortState")).collect {
                  case e: Elem => e
                }.toVector match
                  case Vector(e) => sort.fromXml(p, e)
                  case _ => Left(XLError.InvalidWorkbook("multiple sort states on one worksheet"))
              }
          state.flatMap(st => sortPalette.importDxfs(st.keys.flatMap(_.dxf)).map(st.remap)) match
            case Left(error) => loss(p, error.message)
            case Right(st) =>
              if binary then take(out.editBinary(dst)(st.insertBinary(dst, _)))
              else
                take(
                  out.editXml(dst)(root =>
                    insert(
                      root,
                      st.xml.copy(scope = root.scope),
                      Set(
                        "dataConsolidate",
                        "customSheetViews",
                        "mergeCells",
                        "phoneticPr",
                        "conditionalFormatting",
                        "dataValidations",
                        "hyperlinks",
                        "printOptions",
                        "pageMargins",
                        "pageSetup",
                        "headerFooter",
                        "rowBreaks",
                        "colBreaks",
                        "customProperties",
                        "cellWatches",
                        "ignoredErrors",
                        "drawing",
                        "legacyDrawing",
                        "tableParts",
                        "extLst"
                      )
                    )
                  )
                )
        styleMap.foreach { overlay =>
          val positions = new ConversionStylePositions
          val capture =
            if sourceBinary then
              positions.captureBinary(p, take(source.part(p)), overlay.cellXfForSource)
            else positions.captureXml(take(source.xmlPart(p)), overlay.cellXfForSource)
          take(capture)
          take(out.applyStyles(dst, binary, positions))
        }
        copyProtection(p, dst, XlsbProtection.Owner.Sheet)
        copyHint(p, dst, true)
        val print =
          if sourceBinary then take(XlsbPageSetup.fromBinary(p, take(source.part(p))))
          else XlsbPageSetup.fromXml(take(source.xmlPart(p)))
        val setup = print.setup.map { e =>
          XlsbPageSetup.rid(e).fold(e) { rid =>
            val r = take(
              rels(p)
                .findById(rid)
                .filter(_.`type` == printer)
                .toRight(XLError.ParseError(p, s"missing printer settings $rid"))
            )
            val moved = take(out.transfer(source, manifest, dest(p, r)))
            XlsbPageSetup.related(e, take(out.attach(dst, printer, moved, Some(rid))))
          }
        }
        if print.options.nonEmpty || setup.nonEmpty then
          take(out.setPrint(dst, binary, print.copy(setup = setup)))
      }
      sortPalette.flush()
      chartPaths.toVector.sortBy(p => destIndices(p._1)).foreach { (name, p) =>
        val index = destIndices(name) + 1
        val chartPath = s"xl/chartsheets/sheet$index.$destExt"
        val chartRels = rels(p).relationships.flatMap { r =>
          if r.targetMode.contains("External") then Some(r)
          else if Set(
              XmlUtil.relTypeDrawing,
              XmlUtil.relTypeImage,
              XmlUtil.relTypeVmlDrawing,
              printer
            )(r.`type`)
          then
            val moved = take(out.transfer(source, manifest, dest(p, r)))
            Some(r.copy(target = relative(chartPath, moved)))
          else { loss(p, s"chart sheet relationship ${r.`type`}"); None }
        }
        val payload =
          if binary then take(XlsbChartSheet.binary(p, chartXml(name)))
          else xmlBytes(chartXml(name))
        val typ =
          if binary then "application/vnd.ms-excel.chartsheet"
          else "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
        take(
          out.replaceSheet(
            destMain,
            s"xl/worksheets/sheet$index.$destExt",
            chartPath,
            typ,
            XmlUtil.relTypeChartsheet,
            payload,
            Relationships(chartRels)
          )
        )
      }
      nonGrid.foreach { t =>
        val i = destIndices(t.name) + 1
        val placeholder = s"xl/worksheets/sheet$i.$destExt"
        val moved = s"xl/${t.directory}/sheet$i.$destExt"
        take(
          out.reclassifySheet(
            destMain,
            placeholder,
            moved,
            t.contentType(binary),
            t.relType,
            binary,
            t.dialog
          )
        )
      }
      val connections = connectionPlans.flatMap { (path, plan) =>
        plan match
          case Left(raw) => Some(raw)
          case Right(e) if !binary => Some(xmlBytes(e))
          case Right(e) =>
            val ctx =
              if hasQueryFormulas then
                new XlsbCalculation(
                  fresh,
                  externalBooks = externalBooks,
                  externalDefinitions = externalDefinitions
                ).context(None)
              else XlsbFormula.Context()
            XlsbConnections.binary(path, e, ctx) match
              case Right(data) => Some(data)
              case Left(err) => loss(path, err.message); None
      }
      connections.foreach { bytes =>
        val path = s"xl/connections.$destExt"
        val ct =
          if binary then "application/vnd.ms-excel.connections"
          else "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"
        out.add(path, bytes, ct)
        take(out.attach(destMain, connectionsType, path))
      }
      val connectionIds = connections.flatMap { b =>
        if binary then
          take(
            Biff12.foldFrames("connections", b, Vector.empty[Long])((ids, r) =>
              if r.kind == 201 then r.int(18).map(i => ids :+ java.lang.Integer.toUnsignedLong(i))
              else Right(ids)
            )
          )
        else
          (take(
            com.tjclp.xl.ooxml.XmlSecurity
              .parseSafe(new String(b, java.nio.charset.StandardCharsets.UTF_8), "connections")
          ) \ "connection").flatMap(n => (n \@ "id").toLongOption).toVector
      }.toSet
      val pivotFormats = styleMap.fold(Map.empty[Int, Int])(_.numFmtForSource)
      val sheetOwners = fresh.sheets.zipWithIndex.flatMap { (s, i) =>
        ordinary.get(s.name.value).map(_ -> s"xl/worksheets/sheet${i + 1}.$destExt")
      }
      consumed ++= take(
        ConversionPivots.project(
          source,
          out,
          main,
          destMain,
          sourceBinary,
          binary,
          sheetOwners,
          connectionIds,
          fresh.metadata.date1904,
          pivotFormats,
          loss
        )
      )
      consumed ++= take(
        ConversionQueries.project(
          source,
          out,
          sheetOwners,
          sourceBinary,
          binary,
          connectionIds,
          loss
        )
      )
      if slicerIds.nonEmpty || slicerOwners.nonEmpty then
        val originalIds = catalog
          .map(_.book.tabs.map(t => t.name.value -> Integer.toUnsignedLong(t.sheetId)).toMap)
          .getOrElse(
            bookXml.toList
              .flatMap(_ \ "sheets" \ "sheet")
              .flatMap(e => (e \@ "sheetId").toLongOption.map(i => (e \@ "name") -> i))
              .toMap
          )
        val slicerSheets = fresh.sheets.zipWithIndex.flatMap { (s, i) =>
          for path <- ordinary.get(s.name.value); id <- originalIds.get(s.name.value)
          yield ConversionSlicers.Sheet(path, s"xl/worksheets/sheet${i + 1}.$destExt", id, i + 1L)
        }
        consumed ++= take(
          ConversionSlicers.project(
            source,
            out,
            main,
            destMain,
            sourceBinary,
            binary,
            slicerSheets,
            slicerIds.toMap,
            slicerOwners.toSet,
            fresh.metadata.date1904,
            pivotFormats,
            loss
          )
        )
      val referenceIds = externals.map { (n, b, er) =>
        val part = s"xl/externalLinks/externalLink$n.$destExt"
        val typ =
          if binary then "application/vnd.ms-excel.externalLink"
          else "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
        out.add(part, if binary then take(b.binary) else xmlBytes(b.xml), typ)
        if er.relationships.nonEmpty then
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
      val represented = consumed.iterator.map(com.tjclp.xl.ooxml.OpcPartName.key).toSet
      source.zip.entries().asScala.filterNot(_.isDirectory).foreach { entry =>
        val name = entry.getName
        if !represented(com.tjclp.xl.ooxml.OpcPartName.key(name)) && !out.wasTransferred(name) then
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
