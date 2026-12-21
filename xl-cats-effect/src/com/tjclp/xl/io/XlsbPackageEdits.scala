package com.tjclp.xl.io

import java.nio.file.{Files, FileSystems, Path}
import java.nio.file.attribute.BasicFileAttributeView
import scala.util.Using

import cats.syntax.all.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.context.{SourceContext, XlsbSource}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{
  XlsbRecordEdits,
  XlsbCellTable,
  XlsbEditedCell,
  XlsbFormula,
  XlsbStyles
}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.styles.{CellStyle}
import com.tjclp.xl.styles.font.Font
import java.nio.charset.StandardCharsets
import com.tjclp.xl.ooxml.xlsb.XlsbFontMetrics
import com.tjclp.xl.ooxml.xlsb.{XlsbDirectory, XlsbParts, XlsbTabs}
import com.tjclp.xl.ooxml.SheetRef
import com.tjclp.xl.sheets.{AutoFilterState, FilterCriteria, Sheet}
import com.tjclp.xl.styles.Dxf
import com.tjclp.xl.ooxml.worksheet.CfCodec
import com.tjclp.xl.ooxml.xlsb.{XlsbDxfs, XlsbRuleOverlay, XlsbAnnotationParts}
import com.tjclp.xl.ooxml.{ContentTypes, PreservedSheetKind}
import com.tjclp.xl.ooxml.xlsb.{
  Biff12,
  XlsbStringCompaction,
  XlsbSourceGroups,
  XlsbDynamicMetadata,
  XlsbMetadataAppend
}
import com.tjclp.xl.workbooks.Workbook

/**
 * Reconcile changed model fields against their original BIFF12 records on a verified scratch copy.
 */
private[io] object XlsbPackageEdits:
  private val indexRel = "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex"

  private def unsupported(field: String): XLError =
    XLError.UnsupportedCapability(
      "save edited XLSB",
      field,
      s"The binary record edit for $field is unavailable"
    )

  private final case class Delta(
    path: String,
    before: Sheet,
    after: Sheet,
    edits: Map[ARef, Option[Cell]],
    grid: Option[XlsbAxisProjection.Grid] = None
  ):
    def cellBefore: Sheet = grid.fold(before)(_.model)
    val ordered = edits.toVector.sortBy((ref, _) => (ref.row.index0, ref.col.index0))
    def formulaChanged: Boolean = before.sparklineGroups != after.sparklineGroups || edits.exists {
      (ref, cell) =>
        val old = cellBefore.cells.get(ref).map(_.value)
        val next = cell.map(_.value)
        old != next && !XlsbEditedCell.cacheOnly(old, next) && (old.toList ++ next.toList).exists(
          _.isInstanceOf[CellValue.Formula]
        )
    }

  private def changes(
    path: String,
    original: Sheet,
    target: Sheet,
    grid: Option[XlsbAxisProjection.Grid]
  ): XLResult[Delta] =
    val before = grid.fold(original)(_.model)
    val after = grid.fold(target)(_.retained(target))
    val deleted = before.cells.refs
      .filterNot(after.cells.contains)
      .map(ref => ref -> Option.empty[Cell])
      .toMap
    val edited = after.cells.iterator
      .filter { cell =>
        before.cells.get(cell.ref) != Some(cell) ||
        cell.styleId.exists(id =>
          before.styleRegistry.styles.lift(id.value) != after.styleRegistry.styles.lift(id.value)
        )
      }
      .map(cell => cell.ref -> Some(cell))
      .toMap
    val edits = deleted ++ edited
    Right(Delta(path, original, after, edits, grid))

  private final case class Styles(
    table: WorkbookStyles,
    mapping: Map[(String, ARef), Int],
    parts: Map[String, Array[Byte]],
    dxfs: Vector[Option[Dxf]] = Vector.empty,
    dxfIds: Map[Dxf, Int] = Map.empty,
    newStylePath: Option[String] = None,
    runFonts: Map[String, Int] = Map.empty
  ):
    def layout(sheet: Sheet): Map[Int, Int] =
      sheet.styleRegistry.styles.zipWithIndex.flatMap { (style, i) =>
        if table.cellStyles.lift(i).contains(style) then Some(i -> i)
        else table.cellStyles.zipWithIndex.find(_._1 == style).map(x => i -> x._2)
      }.toMap

  private def planStyles(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    deltas: Vector[Delta]
  ): XLResult[Styles] =
    for
      source <- pkg.optionalPart(c.main, c.rels, XmlUtil.relTypeStyles)(p =>
        pkg.part(p).flatMap(b => XlsbStyles.read(p, b).map(st => (p, b, st)))
      )
      table = source.fold(WorkbookStyles.default)(_._3)
      desired <- deltas.flatTraverse { d =>
        d.ordered.collect { case (ref, Some(cell)) => (ref, cell) }.traverse { (ref, cell) =>
          val xf = cell.styleId.fold(0)(_.value)
          d.after.styleRegistry.styles
            .lift(xf)
            .toRight(XLError.InvalidWorkbook(s"unknown style $xf at ${ref.toA1}"))
            .map { style =>
              (
                (d.path, ref),
                xf,
                d.cellBefore.cells.get(ref).flatMap(_.styleId).map(_.value),
                style
              )
            }
        }
      }
      (existing, newStyles) = desired.partition((_, id, _, style) =>
        table.cellStyles.lift(id).contains(style)
      )
      direct = existing.map((key, id, _, _) => key -> id).toMap
      fonts = deltas
        .flatMap(
          _.ordered
            .collect { case (_, Some(Cell(_, CellValue.RichText(rt), _, _))) =>
              rt.fontSources.flatMap(_._1).toVector
            }
            .flatten
        )
        .distinct
      moreFonts = (fonts ++ deltas.flatMap(
        _.after.comments.valuesIterator.flatMap(_.text.fontSources.flatMap(_._1))
      )).distinct
      rowAndColStyles = deltas
        .flatMap(d =>
          (d.after.rowProperties.valuesIterator
            .flatMap(_.styleId) ++ d.after.columnProperties.valuesIterator.flatMap(_.styleId))
            .flatMap(id => d.after.styleRegistry.styles.lift(id.value))
        )
        .distinct
        .filterNot(table.cellStyles.contains)
      ruleStyles = deltas
        .flatMap(d =>
          CfCodec.collectDxfs(d.after.conditionalFormats) ++ d.after.autoFilter.toList.flatMap {
            case AutoFilterState.Filtered(_, columns) =>
              columns.flatMap(_.criterion match
                case FilterCriteria.ColorFilter(_, _, opt) => opt
                case _ => None)
            case _ => Nil
          }
        )
        .distinct
      rawRuns <- com.tjclp.xl.ooxml.xlsb.XlsbRunFonts
        .prepare(deltas.iterator.flatMap { d =>
          val cells = d.ordered.iterator.collect {
            case (ref, Some(cell @ Cell(_, CellValue.RichText(rt), _, _)))
                if !d.before.cells.get(ref).exists(_.value == cell.value) =>
              rt.fontSources
                .flatMap(_._2)
                .map(s => s"${d.after.name.value}!${ref.toA1}" -> s)
          }.flatten
          val notes = d.after.comments.toVector
            .sortBy((r, _) => (r.row.index0, r.col.index0))
            .iterator
            .filterNot((ref, n) => d.before.comments.get(ref).exists(_.text == n.text))
            .flatMap { (ref, n) =>
              n.text.fontSources
                .flatMap(_._2)
                .map(s => s"${d.after.name.value}!${ref.toA1} note" -> s)
            }
          cells ++ notes
        })
        .flatMap(_.strict)
      needsTable =
        rawRuns.values.nonEmpty || newStyles.nonEmpty || rowAndColStyles.nonEmpty || !moreFonts
          .forall(
            table.fonts.contains
          ) || ruleStyles.nonEmpty
      base <- source match
        case None if needsTable =>
          val parent = c.main.take(c.main.lastIndexOf('/') + 1)
          val path = Iterator
            .from(1)
            .map(n => parent + (if n == 1 then "styles.bin" else s"styles$n.bin"))
            .find(p => pkg.entry(p).isEmpty)
          for
            p <- path.toRight(XLError.InvalidWorkbook("cannot allocate a style part"))
            bytes <- XlsbStyles.write(
              com.tjclp.xl.ooxml.style.StyleIndex.fromStyles(
                Vector(CellStyle.default),
                Map(CellStyle.default.canonicalKey -> com.tjclp.xl.styles.units.StyleId(0)),
                Font.default
              )
            )
          yield Some((p, bytes, WorkbookStyles.default))
        case _ => Right(source)
      plan <-
        if newStyles.isEmpty && rowAndColStyles.isEmpty && moreFonts.forall(table.fonts.contains)
        then Right(Styles(table, direct, Map.empty))
        else
          base.toRight(XLError.InvalidWorkbook("missing style allocation")).flatMap { (p, b, _) =>
            for
              ext <- XlsbStyles.extend(
                p,
                b,
                newStyles.map((_, _, base, style) => base -> style) ++ rowAndColStyles
                  .map(s => None -> s),
                moreFonts
              )
              updated <- XlsbStyles.read(p, ext.bytes)
            yield Styles(
              updated,
              direct ++ newStyles.map(_._1).zip(ext.styleIds),
              Map(p -> ext.bytes)
            )
          }
      withRules <- base match
        case Some((path, originalBytes, _)) =>
          val from = plan.parts.getOrElse(path, originalBytes)
          for
            originalDxfs <- XlsbDxfs.read(path, originalBytes)
            extension <- XlsbRuleOverlay.extendDxfs(path, from, ruleStyles)
          yield plan.copy(
            parts =
              if java.util.Arrays.equals(originalBytes, extension._1) then plan.parts
              else plan.parts.updated(path, extension._1),
            dxfs = originalDxfs,
            dxfIds = extension._2
          )
        case None if ruleStyles.nonEmpty =>
          Left(unsupported("adding the first differential styles part"))
        case None => Right(plan)
      withRuns <- base match
        case Some((path, original, _)) if rawRuns.values.nonEmpty =>
          val current = withRules.parts.getOrElse(path, original)
          for
            bound <- com.tjclp.xl.ooxml.xlsb.XlsbRunFonts
              .bind(path, current, rawRuns, withRules.table.fonts.size)
            table <-
              if java.util.Arrays.equals(current, bound.bytes) then Right(withRules.table)
              else XlsbStyles.read(path, bound.bytes)
          yield withRules.copy(
            table = table,
            runFonts = bound.ids,
            parts =
              if java.util.Arrays.equals(current, bound.bytes) then withRules.parts
              else withRules.parts.updated(path, bound.bytes)
          )
        case _ => Right(withRules)
    yield (source, base) match
      case (None, Some((p, initial, _))) =>
        withRuns.copy(
          parts = withRuns.parts.updated(p, withRuns.parts.getOrElse(p, initial)),
          newStylePath = Some(p)
        )
      case _ => withRuns

  private def newSheetMetrics(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    dir: XlsbDirectory.Plan,
    styles: Styles
  ): XLResult[(Option[Int], Styles)] =
    if dir.worksheets.forall(_.source.nonEmpty) then Right(None -> styles)
    else
      pkg
        .optionalPart(c.main, c.rels, XmlUtil.relTypeStyles) { path =>
          for
            b <- styles.parts.get(path).fold(pkg.part(path))(Right(_))
            known <- XlsbFontMetrics.knownBinary(path, b)
            result <-
              if !known then Right(None -> styles)
              else
                val candidates = c.tabs.collect {
                  case tab if tab.kind.isEmpty || tab.kind.exists(_.isMacro) => tab.path
                }.flatten
                def measured(parts: List[String]): XLResult[Option[Int]] = parts match
                  case Nil => Right(None)
                  case sheet :: rest =>
                    pkg
                      .part(sheet)
                      .flatMap(XlsbFontMetrics.prefixes(sheet, _))
                      .flatMap(_.default match
                        case Some(value) => Right(Some(value))
                        case None => measured(rest))
                measured(candidates.toList).flatMap {
                  case Some(value) => Right(Some(value) -> styles)
                  case None =>
                    XlsbFontMetrics
                      .clearKnown(path, b)
                      .map(clean => None -> styles.copy(parts = styles.parts.updated(path, clean)))
                }
          yield result
        }
        .map(_.getOrElse(None -> styles))

  private def sheetParts(
    pkg: XlsbImport.Package,
    d: Delta,
    styles: Styles,
    context: XlsbFormula.Context,
    date1904: Boolean,
    sheetIndex: Int,
    reserved: Set[String],
    workbook: Workbook,
    objects: Option[XlsbFeatureEdits.Objects],
    newSheetDescent: Option[Int],
    dynamicIndex: Int,
    axisSteps: Vector[com.tjclp.xl.context.XlsbAxisStep]
  ): XLResult[(Map[String, Array[Byte]], Int, XlsbAnnotationParts.Plan)] =
    for
      source <-
        if d.grid.isDefined then Right(d.grid.fold(Array.emptyByteArray)(_.bytes))
        else if pkg.entry(d.path).isDefined then pkg.part(d.path)
        else
          newSheetDescent.fold[XLResult[Array[Byte]]](Right(XlsbTabs.blankWorksheet))(i =>
            XlsbFontMetrics.sheetBinary(
              d.path,
              XlsbTabs.blankWorksheet,
              XlsbFontMetrics.Sheet(Some(BigDecimal(i)), Map.empty)
            )
          )
      groups <- XlsbSourceGroups.prepare(d.path, source, d.cellBefore, d.after, d.edits, context)
      sheet <- XlsbCellTable.edit(
        d.path,
        groups.bytes,
        d.cellBefore,
        groups.after,
        groups.writes,
        { (cell, header, r) =>
          val xf = styles.mapping
            .get((d.path, cell.ref))
            .orElse(cell.styleId.flatMap(id => styles.layout(d.after).get(id.value)))
            .getOrElse(0)
          groups.generated.get(cell.ref) match
            case Some(g) => XlsbSourceGroups.encode(g, cell, header, xf, date1904, dynamicIndex)
            case None =>
              XlsbEditedCell.encode(
                cell,
                d.cellBefore.cells.get(cell.ref),
                r,
                header,
                xf,
                styles.table.fonts,
                styles.table.styleAt(xf).map(_.font),
                context,
                date1904,
                rawFontIds = styles.runFonts
              )
        }
      )
      features <- XlsbFeatureEdits(
        pkg,
        d.path,
        sheet.bytes,
        d.before.copy(rowProperties = d.cellBefore.rowProperties),
        d.after,
        sheetIndex,
        styles.layout(d.after),
        styles.table.fonts,
        context,
        styles.dxfs,
        styles.dxfIds,
        reserved,
        workbook,
        objects,
        rawFontIds = styles.runFonts,
        axisSteps = axisSteps
      )
      rels = XlsbImport.relsPath(d.path)
      indexParts <-
        if pkg.entry(rels).isEmpty then Right(List.empty)
        else
          pkg
            .relationships(rels)
            .flatMap(_.findAllByType(indexRel).toList.traverse { r =>
              for
                p <- pkg.target(d.path, r); oldIndex <- pkg.part(p);
                bytes <-
                  if d.grid.nonEmpty || groups.rewritten then
                    XlsbCellTable.index(d.path, features.sheet)
                  else sheet.indexAfterFeatures(d.path, p, oldIndex, features.sheet)
              yield p -> bytes
            })
    yield (
      (features.parts ++ indexParts.toMap).updated(d.path, features.sheet),
      sheet.removedSharedRefs + d.grid.fold(0)(_.removed),
      features.plan
    )

  private def sharedStringChanges(
    pkg: XlsbImport.Package,
    catalog: XlsbImport.Catalog,
    path: String,
    source: Array[Byte],
    removed: Int,
    edited: Map[String, Array[Byte]],
    forceCompact: Boolean = false
  ): XLResult[Map[String, Array[Byte]]] =
    XlsbRecordEdits.decrementSst(path, source, removed) match
      case Right(bytes) if !forceCompact => Right(Map(path -> bytes))
      case Right(_) | Left(_: XLError.UnsupportedCapability) =>
        for
          total <- Biff12.fold(path, source, 159, 160, 0)((n, r) =>
            if r.kind == 159 then r.int(0) else Right(n)
          )
          manifest <- pkg
            .xmlPart("[Content_Types].xml")
            .flatMap(x =>
              ContentTypes.fromXml(x).left.map(XLError.ParseError("[Content_Types].xml", _))
            )
          revisions = manifest.overrides.collect {
            case (p, t) if t.equalsIgnoreCase("application/vnd.ms-excel.revisionLog") =>
              p.stripPrefix("/") -> true
          }.toVector
          grids = catalog.tabs
            .collect { case t if t.kind.isEmpty || t.kind.exists(_.isMacro) => t.path.toList }
            .flatten
            .map(_ -> false)
          all <- (grids ++ revisions).distinct.traverse { (p, revision) =>
            edited
              .get(p)
              .fold(pkg.part(p))(Right(_))
              .map(b => XlsbStringCompaction.Consumer(p, b, revision))
          }
          compact <- XlsbStringCompaction(path, source, total - removed, all)
        yield compact
      case Left(e) => Left(e)

  def apply(
    temp: Path,
    ctx: SourceContext,
    binary: XlsbSource,
    workbook: Workbook
  ): XLResult[Unit] =
    val original = binary.baseline
    if original.metadata.copy(
        sheetStates = workbook.metadata.sheetStates,
        protection = workbook.metadata.protection,
        fileSharing = workbook.metadata.fileSharing,
        definedNames = workbook.metadata.definedNames
      ) != workbook.metadata
    then Left(unsupported("workbook properties"))
    else
      val config = ReaderConfig(
        maxCompressionRatio = binary.maxCompressionRatio,
        maxUncompressedSize = binary.maxUncompressedSize,
        maxEntryCount = binary.maxEntryCount
      )
      // Titles live on PageSetup, including when only one of the two spans changed.
      val originalNames = original.namesWithPrintSettings(includeAreas = false)
      val requestedNames = workbook.namesWithPrintSettings(includeAreas = false)
      val mayRemoveNames = original.sheets.map(_.name) != workbook.sheets.map(_.name) ||
        originalNames != requestedNames
      val compact =
        if !mayRemoveNames then Right(())
        else
          XlsbImport
            .withPackage(temp, config)(pkg =>
              XlsbRemovalParts.plan(pkg, ctx, originalNames, workbook, requestedNames)
            )
            .map { changes =>
              if changes.nonEmpty then writeParts(temp, changes, Set.empty)
            }
      def plan() = XlsbImport.withPackage(temp, config) { pkg =>
        for
          root <- pkg.relationships("_rels/.rels")
          _ <- Either.cond(
            !root.relationships.exists(_.`type`.endsWith("/digital-signature/origin")),
            (),
            unsupported("re-signing a modified package")
          )
          catalog <- pkg.catalog(model = true)
          axis <- XlsbAxisProjection.prepare(
            pkg,
            catalog,
            binary,
            ReaderConfig(
              maxCompressionRatio = binary.maxCompressionRatio,
              maxUncompressedSize = binary.maxUncompressedSize,
              maxEntryCount = binary.maxEntryCount
            )
          )
          external <- pkg.externalTabs(catalog)
          sourceTabs = catalog.tabs.map(t =>
            XlsbDirectory.SourceTab(
              SheetRef(t.tab.name, t.tab.sheetId, t.tab.relId, t.tab.visibility),
              t.path,
              t.kind.isEmpty
            )
          )
          directory <- XlsbDirectory.plan(
            sourceTabs,
            workbook,
            ctx.sheetPathMapping,
            catalog.rels,
            ctx.partManifest.entries.keySet,
            catalog.main,
            catalog.book.activeTab
          )
          topology = directory.worksheets.exists(
            _.source.isEmpty
          ) || directory.deleted.nonEmpty || original.activeSheetIndex != workbook.activeSheetIndex ||
            original.sheets.map(_.name) != workbook.sheets.map(
              _.name
            ) || original.metadata.sheetStates != workbook.metadata.sheetStates
          renamedNames = directory.worksheets
            .flatMap(w =>
              w.source
                .map(sourceTabs(_).ref.name)
                .filter(_ != w.ref.name)
                .map(n => n.folded -> w.ref.name)
            )
            .toMap
          modelPos = directory.worksheets.zipWithIndex
            .flatMap((w, i) => w.source.map(sourceTabs(_).ref.name -> i))
            .toMap
          expectedNames = axis.fold(originalNames)(_.definedNames).flatMap { n =>
            n.localSheetId match
              case None => Some(n)
              case Some(i) =>
                original.sheets
                  .lift(i)
                  .flatMap(s => modelPos.get(s.name))
                  .map(j => n.copy(localSheetId = Some(j)))
          }
          namesChanged = expectedNames != requestedNames && !(axis.nonEmpty &&
            XlsbAxisProjection.sameNames(
              expectedNames,
              requestedNames,
              catalog.tabs.map(_.tab.name.value)
            ))
          changedNames =
            if namesChanged then requestedNames.filterNot(expectedNames.toSet) else Vector.empty
          chartParts <- XlsbTabParts.charts(
            pkg,
            renamedNames,
            directory.deleted.map(_.ref.name.folded).toSet
          )
          originalByName = original.sheets.map(s => s.name -> s).toMap
          deltas <- directory.worksheets.zip(workbook.sheets).flatTraverse { (slot, after) =>
            val base = slot.source
              .flatMap(sourceTabs.lift)
              .flatMap(t => originalByName.get(t.ref.name))
              .map(s => Workbook.remapChartSheetNames(s.copy(name = after.name), renamedNames))
            val grid = axis.flatMap(_.grids.get(slot.path))
            if base.contains(after) && grid.isEmpty then Right(Vector.empty)
            else changes(slot.path, base.getOrElse(Sheet(after.name)), after, grid).map(Vector(_))
          }
          book <- axis.fold(pkg.part(binary.workbookPart))(a => Right(a.book))
          linked <-
            if topology || namesChanged || deltas.exists(_.formulaChanged) then
              XlsbTabs.rewrite(
                catalog.main,
                book,
                catalog.book,
                directory.slots,
                directory.active,
                ensureSelf = namesChanged || deltas.exists(_.formulaChanged)
              )
            else Right(book)
          scopes = directory.slots.zipWithIndex
            .map((slot, index) => slot.ref.relationshipId -> index)
            .toMap
          scopeByPath = directory.worksheets
            .map(slot => slot.path -> scopes(slot.ref.relationshipId))
            .toMap
          _ <- Either.cond(
            changedNames.forall(_.localSheetId.forall(i => directory.worksheets.isDefinedAt(i))),
            (),
            XLError.InvalidWorkbook("invalid sheet scope for edited defined name")
          )
          physicalNames = changedNames.map(n =>
            n.copy(localSheetId =
              n.localSheetId.map(i => scopes(directory.worksheets(i).ref.relationshipId))
            )
          )
          symbols = deltas.iterator.flatMap { d =>
            val extra = Vector.newBuilder[String]
            com.tjclp.xl.ooxml.xlsb.XlsbCalculation.visitFeatureFormulas(d.after)(s => {
              extra += s; ()
            })
            val formulaCells = d.edits.valuesIterator.flatMap(_.iterator).map(_.value).collect {
              case f: CellValue.Formula => f.expression
            }
            (formulaCells ++ extra.result()).map(scopeByPath(d.path) -> _)
          }
          allocation <- com.tjclp.xl.ooxml.xlsb.XlsbFutureSymbols
            .appendScoped(
              catalog.main,
              linked,
              symbols ++ physicalNames.iterator.map(n => n.localSheetId.getOrElse(-1) -> n.formula),
              catalog.book.tables.linked
            )
          drawingDonors = directory.worksheets
            .zip(workbook.sheets)
            .flatMap { (slot, sheet) =>
              if slot.source.nonEmpty || sheet.drawings.isEmpty then None
              else
                for
                  trace <- sheet.cells.gridTrace.filter(_.fingerprint == ctx.fingerprint)
                  tab <- catalog.tabs.find(_.path.contains(trace.part))
                  donor <- originalByName.get(tab.tab.name)
                yield slot.path -> (trace.part -> donor)
            }
            .toMap
          objectCatalog <-
            if deltas.exists(d =>
                d.before.tables != d.after.tables || d.before.drawings != d.after.drawings
              )
            then
              com.tjclp.xl.ooxml.xlsb.XlsbObjectParts
                .catalog(pkg.manifest.entries.keySet, XlsbFeatureEdits.access(pkg))
                .map(c =>
                  Some(
                    XlsbFeatureEdits.Objects(
                      c.copy(
                        axisSteps = binary.axisSteps.groupBy(_.part),
                        drawingDonors = drawingDonors
                      ),
                      catalog.book.tables.names.map(_.formula)
                    )
                  )
                )
            else Right(None)
          oldTableSymbols <-
            if !workbook.sheets.exists(_.tables.nonEmpty) then
              Right(Map.empty[Int, XlsbFormula.Table])
            else pkg.tableCatalog(catalog)
          tableNames = com.tjclp.xl.ooxml.xlsb.XlsbObjectParts.tableNames(workbook)
          maxTableId = objectCatalog.flatMap(_.catalog.tableIds.values.maxOption).getOrElse(0L)
          sourceIds = oldTableSymbols.map((id, t) =>
            (
              t.sheet.toLowerCase(java.util.Locale.ROOT),
              t.name.toLowerCase(java.util.Locale.ROOT)
            ) -> id
          )
          tableSymbols = directory.worksheets
            .zip(workbook.sheets)
            .flatMap { (slot, sheet) =>
              val originalSheet = slot.source
                .flatMap(sourceTabs.lift)
                .flatMap(tab => originalByName.get(tab.ref.name))
              sheet.allTables.map { t =>
                val old = originalSheet.flatMap { was =>
                  was.tables
                    .get(t.name)
                    .orElse(
                      was.allTables.find(o =>
                        !sheet.tables.contains(o.name) && o.range == t.range && o.columns
                          .map(_.id) == t.columns.map(_.id)
                      )
                    )
                    .flatMap(o =>
                      sourceIds.get((was.name.folded, o.name.toLowerCase(java.util.Locale.ROOT)))
                    )
                }
                val id = old.getOrElse(
                  com.tjclp.xl.ooxml.xlsb.XlsbObjectParts
                    .newTableId(maxTableId, tableNames, t)
                    .toInt
                )
                id -> XlsbFormula
                  .Table(sheet.name.value, t.name, t.displayName, t.range, t.columns.map(_.name))
              }
            }
            .toMap
          named <- com.tjclp.xl.ooxml.xlsb.XlsbNameEdits.write(
            catalog.main,
            allocation._1,
            allocation._2,
            physicalNames,
            external,
            tableSymbols
          )
          (renamed, outputBook) = named
          byPath = directory.worksheets
            .map(s => s.path -> outputBook.tabs.find(_.relId == s.ref.relationshipId))
            .collect { case (p, Some(t)) => p -> t }
            .toMap
          originalStyles <- planStyles(pkg, catalog, deltas)
          (newSheetDescent, styles) <- newSheetMetrics(pkg, catalog, directory, originalStyles)
          needsDynamic = deltas.exists(_.edits.valuesIterator.exists(_.exists(_.value match
            case f: CellValue.Formula => f.kind.isDynamicArray
            case _ => false)))
          metaRel = catalog.rels.findByType(XmlUtil.relTypeSheetMetadata)
          dynamic <-
            if !needsDynamic then Right((0, Map.empty[String, Array[Byte]], Option.empty[String]))
            else
              metaRel match
                case Some(rel) =>
                  for
                    p <- pkg.target(catalog.main, rel)
                    original <- pkg.part(p)
                    appended <- XlsbMetadataAppend.dynamic(p, original)
                  yield (
                    appended._2,
                    Option.when(!(appended._1 eq original))(p -> appended._1).toList.toMap,
                    None
                  )
                case None =>
                  val parent = catalog.main.take(catalog.main.lastIndexOf('/') + 1)
                  val part = Iterator
                    .from(1)
                    .map(i => parent + (if i == 1 then "metadata.bin" else s"metadata$i.bin"))
                    .find(p => !pkg.manifest.entries.contains(p))
                  part
                    .toRight(XLError.InvalidWorkbook("no available metadata part"))
                    .map(p => (1, Map(p -> XlsbDynamicMetadata.part), Some(p)))
          patched <- deltas.foldM(
            Vector.empty[(Map[String, Array[Byte]], Int, XlsbAnnotationParts.Plan)]
          ) { (done, d) =>
            byPath.get(d.path).toRight(XLError.InvalidWorkbook("missing source tab")).flatMap {
              tab =>
                sheetParts(
                  pkg,
                  d,
                  styles,
                  outputBook
                    .context(tab, external)
                    .copy(tables = tableSymbols, currentSheet = Some(tab.name.value)),
                  workbook.metadata.date1904,
                  directory.worksheets.indexWhere(_.path == d.path),
                  done.iterator.flatMap(_._1.keysIterator).toSet,
                  workbook,
                  objectCatalog,
                  newSheetDescent,
                  dynamic._1,
                  binary.axisSteps.filter(_.part == d.path)
                ).map(done :+ _)
            }
          }
          recalc <-
            if axis.nonEmpty || topology || namesChanged || deltas
                .exists(d => d.edits.nonEmpty || d.before.tables != d.after.tables)
            then XlsbRecordEdits.recalculate(binary.workbookPart, renamed)
            else Right(renamed)
          editedProtection <- com.tjclp.xl.ooxml.xlsb.XlsbProtectionEdits.book(
            binary.workbookPart,
            recalc,
            original.metadata.protection,
            workbook.metadata.protection
          )
          protectedBook <- com.tjclp.xl.ooxml.xlsb.XlsbFileSharing.overlay(
            binary.workbookPart,
            editedProtection,
            original.metadata.fileSharing,
            workbook.metadata.fileSharing
          )
          removedRefs <- directory.deleted.flatTraverse(
            _.path.toList.toVector.traverse(p =>
              pkg
                .part(p)
                .flatMap(b =>
                  XlsbStringCompaction.references(XlsbStringCompaction.Consumer(p, b, false))
                )
            )
          )
          removed = patched.map(_._2).sum + removedRefs.sum
          stagedSheets = axis.fold(Map.empty[String, Array[Byte]])(
            _.extraParts
          ) ++ patched.iterator
            .flatMap(_._1)
            .toMap
          sheetBytes <- axis.fold[XLResult[Map[String, Array[Byte]]]](Right(stagedSheets))(
            _.pivots(pkg, catalog, stagedSheets)
          )
          sst <- catalog.rels
            .findByType(XmlUtil.relTypeSharedStrings)
            .filter(_ => removed != 0 || directory.deleted.nonEmpty)
            .traverse { rel =>
              for
                path <- pkg.target(binary.workbookPart, rel)
                source <- pkg.part(path)
                newTabs = directory.slots.map { s =>
                  s.source
                    .flatMap(catalog.tabs.lift)
                    .getOrElse(
                      XlsbImport.TabPart(
                        XlsbParts
                          .Tab(s.ref.name, s.ref.relationshipId, s.ref.state, s.ref.sheetId),
                        directory.worksheets.find(_.ref == s.ref).map(_.path),
                        None
                      )
                    )
                }
                changes <- sharedStringChanges(
                  pkg,
                  catalog.copy(tabs = newTabs),
                  path,
                  source,
                  removed,
                  sheetBytes,
                  forceCompact = directory.deleted.nonEmpty
                )
              yield changes
            }
          graph <- XlsbTabParts(
            pkg,
            catalog,
            directory,
            axis.nonEmpty || topology || namesChanged || deltas.exists(_.formulaChanged),
            styles.newStylePath
          )
          annotated = patched
            .map(_._3)
            .filter(p => p.overrides.nonEmpty || p.defaults.nonEmpty || p.removed.nonEmpty)
          types <-
            if annotated.isEmpty then Right(Map.empty[String, Array[Byte]])
            else
              for
                xml <- graph.parts
                  .get("[Content_Types].xml")
                  .fold(pkg.xmlPart("[Content_Types].xml"))(b =>
                    com.tjclp.xl.ooxml.XmlSecurity
                      .parseSafe(new String(b, StandardCharsets.UTF_8), "[Content_Types].xml")
                  )
                originalTypes <- ContentTypes
                  .fromXml(xml)
                  .left
                  .map(XLError.ParseError("[Content_Types].xml", _))
              yield Map(
                "[Content_Types].xml" -> XmlUtil
                  .compact(annotated.foldLeft(originalTypes)((t, p) => p.contentTypes(t)).toXml)
                  .getBytes(StandardCharsets.UTF_8)
              )
          meta <- dynamic._3.traverse { p =>
            val rp = XlsbImport.relsPath(catalog.main)
            def partXml(name: String) = (graph.parts ++ types)
              .get(name)
              .fold(pkg.xmlPart(name))(data =>
                com.tjclp.xl.ooxml.XmlSecurity
                  .parseSafe(new String(data, StandardCharsets.UTF_8), name)
              )
            for
              xml <- partXml(rp)
              rs <- com.tjclp.xl.ooxml.Relationships
                .fromXml(xml)
                .left
                .map(XLError.ParseError(rp, _))
              manifest <- partXml("[Content_Types].xml")
              ct <- ContentTypes
                .fromXml(manifest)
                .left
                .map(XLError.ParseError("[Content_Types].xml", _))
              metadataRel = com.tjclp.xl.ooxml.Relationship(
                s"rId${com.tjclp.xl.ooxml.Relationships.maxNumericId(rs.relationships) + 1}",
                XmlUtil.relTypeSheetMetadata,
                com.tjclp.xl.ooxml.OpcPartName.relative(catalog.main, p)
              )
              newRels = com.tjclp.xl.ooxml.Relationships(rs.relationships :+ metadataRel)
              newTypes = ct.copy(overrides =
                ct.overrides.updated("/" + p, XlsbDynamicMetadata.contentType)
              )
            yield Map(
              rp -> XmlUtil.compact(newRels.toXml).getBytes(StandardCharsets.UTF_8),
              "[Content_Types].xml" -> XmlUtil
                .compact(newTypes.toXml)
                .getBytes(StandardCharsets.UTF_8)
            )
          }
          staged = (sheetBytes ++ sst.getOrElse(
            Map.empty
          ) ++ styles.parts ++ graph.parts ++ types ++ dynamic._2 ++ meta.getOrElse(
            Map.empty
          ) ++ chartParts
            .filterNot((p, _) =>
              graph.removed(p) || sheetBytes.contains(p) || annotated.exists(_.removed(p))
            ))
            .updated(binary.workbookPart, protectedBook)
          removedParts = graph.removed ++ annotated.flatMap(_.removed)
          complete <- axis.fold[XLResult[Map[String, Array[Byte]]]](Right(staged))(plan =>
            plan
              .tableParts(pkg, catalog, staged, removedParts)
              .flatMap(parts =>
                XlsbAxisFutureParts(pkg, catalog, plan.tableParts, parts, removedParts).flatMap(
                  updated =>
                    ThreadedCommentParts
                      .shift(pkg, catalog, plan.tableParts, updated, removedParts)
                )
              )
              .flatMap(parts =>
                XlsbAxisChartParts(
                  pkg,
                  original,
                  workbook,
                  plan.pivots.edits,
                  renamedNames,
                  parts,
                  removedParts
                )
              )
          )
        yield (
          complete.map((p, bytes) => pkg.physicalName(p) -> bytes),
          removedParts.map(pkg.physicalName)
        )
      }
      compact
        .flatMap(_ => plan())
        .map((replacements, removed) => writeParts(temp, replacements, removed))

  /**
   * Edit only the fingerprint-verified staging archive, before publishing its completed contents.
   */
  private def writeParts(
    temp: Path,
    replacements: Map[String, Array[Byte]],
    removed: Set[String]
  ): Unit =
    val headers = XlsbZipHeaderNames.reconcile(temp)
    Using.resource(FileSystems.newFileSystem(temp)) { fs =>
      // ZipFS writes both DOS local time and a UTC extra field for modified entries.
      // A pre-DOS instant clamps to the same DOS epoch in every time zone.
      val stamp = java.nio.file.attribute.FileTime.fromMillis(0L)
      def stampEntry(path: Path): Unit =
        Files
          .getFileAttributeView(path, classOf[BasicFileAttributeView])
          .setTimes(stamp, stamp, stamp)
      def ensureDirectory(dir: Path): Unit =
        if !Files.exists(dir) then
          Option(dir.getParent).foreach(ensureDirectory)
          Files.createDirectory(dir)
          stampEntry(dir)
      headers.regenerate.filterNot(n => removed(n) || replacements.contains(n)).foreach { name =>
        stampEntry(fs.getPath("/" + name))
      }
      removed.toVector.sorted.foreach(name => Files.deleteIfExists(fs.getPath("/" + name)))
      replacements.toVector.sortBy(_._1).foreach { (name, bytes) =>
        val path = fs.getPath("/" + name)
        Option(path.getParent).foreach(ensureDirectory)
        Files.write(path, bytes)
        stampEntry(path)
      }
    }
    headers.restoreTimes(temp, replacements.keySet ++ headers.regenerate)
