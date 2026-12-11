package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets
import java.time.LocalDateTime
import java.util.Locale
import java.util.zip.{ZipEntry, ZipOutputStream}

import scala.util.Using
import scala.util.boundary, boundary.break
import scala.xml.Elem

import cats.syntax.all.*

import com.tjclp.xl.addressing.{CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{
  ContentTypes,
  DefaultTheme,
  DocProps,
  Relationship,
  Relationships,
  XlsxWriter,
  XmlUtil
}
import com.tjclp.xl.drawings.Drawing
import com.tjclp.xl.ooxml.drawing.OoxmlDrawing
import com.tjclp.xl.ooxml.worksheet.{AutoFilterCodec, CfCodec, HyperlinkEntry, collectHyperlinks}
import com.tjclp.xl.styles.Dxf
import com.tjclp.xl.ooxml.VmlDrawing
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

/** Deterministic creation of an unencrypted XLSB package from a fresh workbook. */
object XlsbWriter:
  private val workbookPath = "xl/workbook.bin"
  private val stringsPath = "xl/sharedStrings.bin"
  private val workbookType = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"
  private val sheetType = "application/vnd.ms-excel.worksheet"
  private val stringsType = "application/vnd.ms-excel.sharedStrings"

  private def unsupported(feature: String): XLError =
    XLError.UnsupportedCapability("write XLSB", feature, "Use XLSX for this workbook feature.")

  /** Build and verify the parts before producing ZIP output. */
  def writeToBytes(workbook: Workbook): XLResult[Array[Byte]] =
    parts(workbook).flatMap { entries =>
      val buffer = new ByteArrayOutputStream()
      Using(new ZipOutputStream(buffer)) { zip =>
        entries.foreach { (name, bytes) =>
          val entry = new ZipEntry(name)
          // A fixed DOS local timestamp also avoids timezone-dependent extra fields.
          entry.setTimeLocal(LocalDateTime.of(1980, 1, 2, 0, 0))
          zip.putNextEntry(entry)
          zip.write(bytes)
          zip.closeEntry()
        }
      }.toEither.left.map(e => XLError.IOError(e.toString)).map(_ => buffer.toByteArray)
    }

  /**
   * Pre-scanned state of streamed worksheet bodies. The row writer emits the actual body and
   * shared-string parts from its spill files during ZIP assembly.
   */
  private[xl] final case class StreamParts(
    indices: Vector[Int],
    styles: com.tjclp.xl.ooxml.style.StyleIndex,
    hasStrings: Boolean,
    hasFormulas: Boolean,
    hasDynamic: Boolean,
    generatedNames: Vector[String] = Vector.empty,
    extraFontRecords: Vector[Vector[Byte]] = Vector.empty
  )

  private[xl] def parts(
    wb: Workbook,
    stream: Option[StreamParts] = None,
    externalBooks: Vector[(String, Vector[String])] = Vector.empty,
    runFonts: Option[XlsbRunFonts.Prepared] = None,
    storedNotes: Map[Int, com.tjclp.xl.ooxml.OoxmlComments] = Map.empty,
    packageHasFormulas: Boolean = false,
    externalDefinitions: Map[Int, XlsbExternalNames.Symbols] = Map.empty,
    conversionStyleMapping: Boolean = false,
    preparedCalculation: Option[XlsbCalculation] = None
  ): XLResult[Vector[(String, Array[Byte])]] =
    for
      _ <- validateBook(wb)
      calculation = preparedCalculation.getOrElse(
        new XlsbCalculation(
          wb,
          stream.exists(_.hasFormulas) || packageHasFormulas,
          stream.fold(Vector.empty[String])(_.generatedNames),
          externalBooks,
          externalDefinitions
        )
      )
      calculationRecords <- calculation.workbookRecords
      sharing <- wb.metadata.fileSharing
        .traverse(XlsbFileSharing.records)
        .map(_.getOrElse(Array.emptyByteArray))
      protection <- com.tjclp.xl.ooxml.ProtectionXml
        .bookElement(None, wb.metadata.protection)
        .traverse(XlsbProtection.binary(_, XlsbProtection.Owner.Book))
        .map(_.getOrElse(Array.emptyByteArray))
      (tables, tableIds, _) = XlsxWriter.buildTablesData(wb, Map.empty)
      tableParts <- wb.sheets.indices.toVector.flatTraverse { i =>
        tables.getOrElse(i, Seq.empty).toVector.traverse { (t, id) =>
          XlsbTables
            .write(t, id, calculation.context(Some(i)))
            .map(bytes => s"xl/tables/table$id.bin" -> bytes)
        }
      }
      comments = XlsxWriter.buildCommentsData(wb) ++ storedNotes
      basicStyles = XlsbWriteStyles.from(wb, comments)
      dxfs = wb.sheets
        .flatMap(s =>
          CfCodec.collectDxfs(s.conditionalFormats) ++ AutoFilterCodec.dxfs(s.autoFilter)
        )
        .distinct
      dxfIds = dxfs.zipWithIndex.toMap
      index = stream.fold(basicStyles.index)(_.styles)
      outputIndex <-
        if conversionStyleMapping then XlsbStyleWriter.conversionIndex(index) else Right(index)
      basicBytes <- XlsbStyleWriter.write(
        outputIndex,
        dxfs,
        allowUnmodeledXml = conversionStyleMapping
      )
      prepared <- runFonts.fold(XlsbRunFonts.of(wb).flatMap(_.strict))(Right(_))
      streamed = stream
        .fold(Vector.empty[Vector[Byte]])(_.extraFontRecords)
        .zipWithIndex
        .map((b, i) => s"native stream font $i" -> b)
      rich <- XlsbRunFonts.bind(
        "xl/styles.bin",
        basicBytes,
        prepared.copy(values = streamed ++ prepared.values),
        index.fonts.size
      )
      styleBytes = rich.bytes
      styles = basicStyles.copy(rawFonts = rich.ids, extraFonts = rich.fontCount - index.fonts.size)
      commentParts <- comments.toVector.sortBy(_._1).traverse { (i, notes) =>
        XlsbComments.write(notes, styles).map { data =>
          Vector(s"xl/comments${i + 1}.bin" -> data) ++ Option.when(notes.comments.nonEmpty)(
            s"xl/drawings/vmlDrawing${i + 1}.vml" ->
              VmlDrawing.generateForComments(notes, i).getBytes(StandardCharsets.UTF_8)
          )
        }
      }
      groups <- wb.sheets.zipWithIndex.traverse { (s, i) =>
        XlsbFormulaGroups.plan(s, calculation.context(Some(i)))
      }
      needsMetadata = stream.exists(_.hasDynamic) || groups.exists(_.exists(_.dynamic))
      strings <- XlsbWriteStrings.from(wb, styles, groups)
      sst = strings.part
      drawings = XlsxWriter.planDrawingWrites(wb, None, wb.sheets.indices.toSet)
      links = wb.sheets.map(s => collectHyperlinks(s))
      worksheets <- wb.sheets.zipWithIndex.traverse { (sheet, index) =>
        worksheet(
          sheet,
          strings,
          styles,
          styles.bySheet.getOrElse(index, Map.empty),
          calculation.context(Some(index)),
          groups(index),
          dxfIds,
          wb.metadata.date1904,
          links(index),
          drawings.sheetRelAdditions.get(index),
          tables.getOrElse(index, Seq.empty).map(_._2)
        )
          .map(b => s"xl/worksheets/sheet${stream.fold(index + 1)(_.indices(index))}.bin" -> b)
      }
    yield
      def xml(elem: Elem): Array[Byte] = XmlUtil.compact(elem).getBytes(StandardCharsets.UTF_8)
      val drawingParts = drawings.parts.map((path, p) => path -> xml(p.toXml)) ++
        drawings.rels.map((path, p) => path -> xml(p.toXml)) ++
        drawings.chartParts.map((path, p) => path -> xml(p.toXml)) ++
        drawings.media.map((path, p) => path -> p.toArray)
      val worksheetRels = links.zipWithIndex.flatMap { (entries, index) =>
        val external = entries.filter(_.external).distinctBy(_.relId).map { link =>
          Relationship(
            link.relId,
            XmlUtil.relTypeHyperlink,
            link.target.takeWhile(_ != '#'),
            Some("External")
          )
        }
        val noteRels = comments.get(index).toList.flatMap { notes =>
          List(
            Relationship("rIdComments1", XmlUtil.relTypeComments, s"../comments${index + 1}.bin")
          ) ++
            Option
              .when(notes.comments.nonEmpty)(
                Relationship(
                  "rIdVml1",
                  XmlUtil.relTypeVmlDrawing,
                  s"../drawings/vmlDrawing${index + 1}.vml"
                )
              )
              .toList
        }
        val tableRels = tables.getOrElse(index, Seq.empty).map { (_, id) =>
          Relationship(s"rIdTable$id", XmlUtil.relTypeTable, s"../tables/table$id.bin")
        }
        val rels = external ++ drawings.sheetRelAdditions.get(index) ++ noteRels ++ tableRels
        Option.when(rels.nonEmpty)(
          s"xl/worksheets/_rels/sheet${index + 1}.bin.rels" -> xml(Relationships(rels).toXml)
        )
      }
      val core = DocProps.buildCoreXml(wb.metadata)
      val app = DocProps.buildAppXml(wb.metadata)
      val paths = worksheets.map(_._1)
      val rootRels = Relationships.root(workbookPath).withDocProps(core.isDefined, app.isDefined)
      val sheetRels = paths.zipWithIndex.map { (path, index) =>
        Relationship(s"rId${index + 1}", XmlUtil.relTypeWorksheet, path.stripPrefix("xl/"))
      }
      val hasStrings = stream.fold(sst.nonEmpty)(_.hasStrings)
      val sstRel = Option.when(hasStrings)(
        Relationship(s"rId${paths.size + 2}", XmlUtil.relTypeSharedStrings, "sharedStrings.bin")
      )
      val styleRel = Relationship(s"rId${paths.size + 1}", XmlUtil.relTypeStyles, "styles.bin")
      val themeRel = Relationship(s"rId${paths.size + 3}", XmlUtil.relTypeTheme, "theme/theme1.xml")
      val metadataRel = Option.when(needsMetadata)(
        Relationship(s"rId${paths.size + 4}", XmlUtil.relTypeSheetMetadata, "metadata.bin")
      )
      val metadataPart =
        Option.when(needsMetadata)(XlsbDynamicMetadata.path -> XlsbDynamicMetadata.part)
      val metadataOverride = metadataPart.map(p => ("/" + p._1) -> XlsbDynamicMetadata.contentType)
      val overrides = paths.map(p => s"/$p" -> sheetType).toMap ++
        Map(
          s"/$workbookPath" -> workbookType,
          "/xl/styles.bin" -> "application/vnd.ms-excel.styles",
          "/xl/theme/theme1.xml" -> XmlUtil.ctTheme
        ) ++ Option.when(hasStrings)(s"/$stringsPath" -> stringsType)
      val tableOverrides = tableIds.iterator
        .map(id => s"/xl/tables/table$id.bin" -> "application/vnd.ms-excel.table")
        .toMap
      val noteOverrides = comments.keysIterator
        .map(i => s"/xl/comments${i + 1}.bin" -> "application/vnd.ms-excel.comments")
        .toMap
      val vmlDefault = Option.when(comments.nonEmpty)("vml" -> XmlUtil.ctVmlDrawing)
      val types =
        ContentTypes(
          Map("rels" -> XmlUtil.ctRelationships, "xml" -> "application/xml") ++ vmlDefault,
          overrides ++ noteOverrides ++ tableOverrides ++ metadataOverride
        )
          .withDocPropsOverrides(core.isDefined, app.isDefined)
          .withDrawingOverrides(drawings.allPartPaths)
          .withChartOverrides(drawings.allChartPartPaths)
          .withImageDefaults(drawings.imageDefaults)
      Vector(
        "[Content_Types].xml" -> xml(types.toXml),
        "_rels/.rels" -> xml(rootRels.toXml),
        workbookPath -> workbookPart(wb, calculationRecords, protection, sharing),
        "xl/styles.bin" -> styleBytes,
        DefaultTheme.path -> DefaultTheme
          .forPalette(wb.metadata.theme)
          .getBytes(StandardCharsets.UTF_8),
        "xl/_rels/workbook.bin.rels" -> xml(
          Relationships((sheetRels :+ styleRel :+ themeRel) ++ sstRel ++ metadataRel).toXml
        )
      ) ++ worksheets ++ worksheetRels ++ drawingParts ++ tableParts ++ metadataPart ++ commentParts.flatten ++ sst
        .map(
          stringsPath -> _
        ) ++ core.map(e => DocProps.corePath -> xml(e)) ++ app.map(e => DocProps.appPath -> xml(e))

  private def validateBook(wb: Workbook): XLResult[Unit] =
    val names = wb.sheets.map(_.name)
    val tableNames = wb.sheets
      .flatMap(_.tables.values)
      .flatMap(t => Vector(t.name, t.displayName).map(_.toLowerCase(Locale.ROOT)).distinct)
    if wb.sourceContext.nonEmpty then Left(unsupported("source package preservation"))
    else if tableNames.distinct.size != tableNames.size then
      Left(XLError.InvalidWorkbook("duplicate XLSB table names"))
    else if names.isEmpty then Left(XLError.InvalidWorkbook("XLSB requires at least one sheet"))
    else if names.distinctBy(_.value.toLowerCase(Locale.ROOT)).size != names.size then
      Left(XLError.InvalidWorkbook("duplicate XLSB sheet names"))
    else if wb.metadata.sheetStates.keySet.diff(names.toSet).nonEmpty then
      Left(XLError.InvalidWorkbook("sheet state refers to an absent sheet"))
    else if wb.metadata.sheetStates.valuesIterator.flatten.exists(s =>
        s != "visible" && s != "hidden" && s != "veryHidden"
      )
    then Left(XLError.InvalidWorkbook("unknown sheet visibility"))
    else if !names
        .lift(wb.activeSheetIndex)
        .exists(n => wb.metadata.sheetStates.get(n).flatten.forall(_ == "visible"))
    then Left(XLError.InvalidWorkbook("the active XLSB sheet must exist and be visible"))
    else if wb.sheets.exists(_.drawings.exists {
        case Drawing.Preserved(raw) => OoxmlDrawing.hasRelationshipRefs(raw)
        case _ => false
      })
    then Left(unsupported("drawing fragment with unresolved source relationships"))
    else names.traverse_(n => SheetName(n.value).left.map(XLError.InvalidSheetName(n.value, _)))

  private def workbookPart(
    wb: Workbook,
    calculationRecords: Array[Byte],
    protection: Array[Byte],
    sharing: Array[Byte]
  ): Array[Byte] =
    Biff12Out.encode { book =>
      book.record(131) // BrtBeginBook
      book.bytes(sharing)
      book.record(
        153,
        Biff12Out.encode { p =>
          p.int(if wb.metadata.date1904 then 1 else 0)
          p.int(0)
          p.wideString("")
        }
      )
      book.bytes(protection)
      book.record(135) // BrtBeginBookViews
      book.record(
        158,
        Biff12Out.encode { p =>
          p.int(0)
          p.int(0)
          p.int(16000)
          p.int(9000)
          p.int(600) // tab strip share in thousandths
          p.int(
            wb.sheets.indexWhere(s =>
              wb.metadata.sheetStates.get(s.name).flatten.forall(_ == "visible")
            )
          )
          p.int(wb.activeSheetIndex)
          p.byte(0x78) // scrollbars, sheet tabs and date grouping enabled
        }
      )
      book.record(136)
      book.record(143) // BrtBeginBundleShs
      wb.sheets.zipWithIndex.foreach { (sheet, index) =>
        val state = wb.metadata.sheetStates.get(sheet.name).flatten match
          case Some("hidden") => 1
          case Some("veryHidden") => 2
          case _ => 0
        book.record(
          156,
          Biff12Out.encode { p =>
            p.int(state)
            p.int(index + 1)
            p.wideString(s"rId${index + 1}")
            p.wideString(sheet.name.value)
          }
        )
      }
      book.record(144)
      book.bytes(calculationRecords)
      book.record(132)
    }

  private[xlsb] def writeRange(p: Biff12Out, r: CellRange): Unit =
    p.int(r.rowStart.index0)
    p.int(r.rowEnd.index0)
    p.int(r.colStart.index0)
    p.int(r.colEnd.index0)

  private def worksheet(
    sheet: Sheet,
    sst: XlsbWriteStrings,
    styles: XlsbWriteStyles,
    styleIds: Map[Int, Int],
    formulaContext: XlsbFormula.Context,
    groups: Vector[XlsbFormulaGroups.Group],
    dxfIds: Map[Dxf, Int],
    date1904: Boolean,
    links: Seq[HyperlinkEntry],
    drawing: Option[Relationship],
    tableIds: Seq[Long]
  ): XLResult[Array[Byte]] = boundary:
    val extent = sheet.cells.extent
    def inGrid(r: CellRange): Boolean =
      r.rowStart.index0 >= 0 && r.rowEnd.index0 <= Row.MaxIndex0 &&
        r.colStart.index0 >= 0 && r.colEnd.index0 <= Column.MaxIndex0
    if !extent.forall(inGrid) || !sheet.mergedRanges.forall(inGrid) then
      break(
        Left(
          XLError.InvalidWorkbook(s"cell or merge outside the XLSB grid in '${sheet.name.value}'")
        )
      )
    Right(Biff12Out.encode { out =>
      out.record(129)
      out.bytes(
        XlsbSheetLayout
          .prefix(sheet, styleIds, groups.map(_.range))
          .fold(e => break(Left(e)), identity)
      )
      out.record(145)
      val all = sheet.cells.iterator.buffered
      val groupRows = new XlsbFormulaGroups.Rows(groups)
      val propertyRows =
        sheet.rowProperties.keysIterator.map(_.index0).toVector.sorted.iterator.buffered
      while all.hasNext || propertyRows.hasNext || groupRows.nextRow.isDefined do
        val storedRow = math.min(
          all.headOption.fold(Int.MaxValue)(_.row.index0),
          propertyRows.headOption.getOrElse(Int.MaxValue)
        )
        val row = math.min(storedRow, groupRows.nextRow.getOrElse(Int.MaxValue))
        if propertyRows.headOption.contains(row) then propertyRows.next()
        val cells = Vector.newBuilder[Cell]
        while all.hasNext && all.head.row.index0 == row do cells += all.next()
        val batch = groupRows.cells(row, cells.result()).fold(e => break(Left(e)), identity)
        val spans = rowSpans(batch)
        val hdr =
          XlsbSheetLayout.rowHeader(sheet, row, spans, styleIds).fold(e => break(Left(e)), identity)
        out.record(0, hdr)
        batch.foreach { (c, group) =>
          writeCell(out, c, group, sst, sheet, styles, styleIds, formulaContext, date1904).left
            .foreach(e => break(Left(e)))
        }
      out.record(146)
      com.tjclp.xl.ooxml.ProtectionXml.sheetElement(None, sheet.protection).foreach { e =>
        XlsbProtection.binary(e, XlsbProtection.Owner.Sheet) match
          case Left(err) => break(Left(err))
          case Right(p) => out.bytes(p)
      }
      out.bytes(XlsbFilters.write(sheet.autoFilter, dxfIds).fold(e => break(Left(e)), identity))
      out.bytes(XlsbSheetLayout.merges(sheet).fold(e => break(Left(e)), identity))
      val encodeRule = (text: String, at: com.tjclp.xl.addressing.ARef) =>
        XlsbFormula.encode(text, at, formulaContext, shared = true)
      out.bytes(
        XlsbConditionalFormats
          .write(sheet.conditionalFormats, encodeRule, dxfIds)
          .fold(e => break(Left(e)), identity)
      )
      out.bytes(
        XlsbValidations
          .write(sheet.dataValidations, encodeRule)
          .fold(e => break(Left(e)), identity)
      )
      links.foreach { link =>
        val range =
          CellRange.parse(link.ref).fold(e => break(Left(XLError.InvalidWorkbook(e))), identity)
        val location =
          if link.external then
            link.target.indexOf('#') match
              case -1 => ""
              case i => link.target.drop(i + 1)
          else link.target.stripPrefix("#")
        if location.length >= 2084 || link.tooltip.exists(_.length >= 256) then
          break(Left(XLError.InvalidWorkbook(s"XLSB hyperlink field too long at ${link.ref}")))
        out.record(
          494,
          Biff12Out.encode { p =>
            writeRange(p, range)
            p.wideString(link.relId)
            p.wideString(location)
            p.wideString(link.tooltip.getOrElse(""))
            p.wideString(link.display.getOrElse(""))
          }
        )
      }
      out.bytes(XlsbSheetLayout.printSettings(sheet).fold(e => break(Left(e)), identity))
      drawing.foreach(rel => out.record(550, Biff12Out.encode(_.wideString(rel.id))))
      if sheet.comments.nonEmpty then out.record(551, Biff12Out.encode(_.wideString("rIdVml1")))
      if tableIds.nonEmpty then
        out.record(660, Biff12Out.encode(_.int(tableIds.size)))
        tableIds.foreach(id => out.record(661, Biff12Out.encode(_.wideString(s"rIdTable$id"))))
        out.record(662)
      out.bytes(
        XlsbSparklines
          .write(sheet.sparklineGroups, formulaContext)
          .fold(e => break(Left(e)), identity)
      )
      out.record(130)
    })

  /** Both writers supply column-ordered rows. BrtRowHdr needs one span per 1024-column block. */
  private[xl] def rowSpans(
    batch: Vector[(Cell, Option[XlsbFormulaGroups.Group])]
  ): Vector[(Int, Int)] =
    if batch.isEmpty then Vector.empty
    else
      val first = batch(0)._1.col.index0
      val last = batch(batch.size - 1)._1.col.index0
      if first / 1024 == last / 1024 then Vector(first -> last)
      else
        val spans = Vector.newBuilder[(Int, Int)]
        @scala.annotation.tailrec
        def scan(i: Int, low: Int, high: Int): Unit =
          if i == batch.size then spans += low -> high
          else
            val col = batch(i)._1.col.index0
            if col / 1024 == low / 1024 then scan(i + 1, low, col)
            else
              spans += low -> high
              scan(i + 1, col, col)
        scan(1, first, first)
        spans.result()

  private[xlsb] val errorCodes = Map(
    CellError.Null -> 0,
    CellError.Div0 -> 7,
    CellError.Value -> 15,
    CellError.Ref -> 23,
    CellError.Name -> 29,
    CellError.Num -> 36,
    CellError.NA -> 42,
    CellError.GettingData -> 43
  )

  /**
   * A complete BIFF12 cell record for a replacement value. Reuse all eight bytes of a source Cell
   * header (coordinate, style and phonetic flag). Text is inline so the original shared string
   * table and every index into it remain usable.
   */
  private[xl] def literalRecord(
    value: CellValue,
    header: Array[Byte],
    date1904: Boolean
  ): XLResult[Array[Byte]] =
    encodeLiteral(value, header, date1904, "XLSB cell")

  /** What-if table results use ordinary scalar records but have binary64 cache semantics. */
  private[xl] def cachedScalarRecord(
    value: CellValue,
    header: Array[Byte],
    date1904: Boolean
  ): XLResult[Array[Byte]] =
    encodeLiteral(value, header, date1904, "formula cache", cached = true)

  private def writeCell(
    out: Biff12Out,
    c: Cell,
    group: Option[XlsbFormulaGroups.Group],
    sst: XlsbWriteStrings,
    sheet: Sheet,
    styles: XlsbWriteStyles,
    ids: Map[Int, Int],
    formulaContext: XlsbFormula.Context,
    date1904: Boolean
  ): XLResult[Unit] =
    styles.xf(c, sheet, ids).flatMap { xf =>
      def header = Biff12Out.encode { p => p.int(c.col.index0); p.int(xf) }
      group match
        case Some(g) =>
          val master = c.ref == g.range.start
          val cache = c.value match
            case f: CellValue.Formula => f.cachedValue
            case v => Some(v)
          if master && g.dynamic then out.record(49, Biff12Out.encode(_.int(1)))
          val record =
            if g.array then
              XlsbCalculation.cachedRecord(
                cache,
                header,
                g.pointer,
                g.calculate || cache.isEmpty,
                date1904
              )
            else cachedScalarRecord(cache.getOrElse(CellValue.Empty), header, date1904)
          record.map { bytes =>
            out.bytes(bytes)
            if master then out.bytes(g.master)
          }
        case None =>
          c.value match
            case _: CellValue.Text | _: CellValue.RichText =>
              sst
                .indexOf(c.value, styles.baseFont(xf))
                .toRight(XLError.InvalidWorkbook(s"missing shared string at ${c.toA1}"))
                .map { i =>
                  out.cellHeader(7, c.col.index0, xf, 4)
                  out.int(i)
                }
            case CellValue.Formula(_, cache, d: com.tjclp.xl.cells.FormulaKind.DataTable)
                if c.ref != d.ref.start =>
              cachedScalarRecord(cache.getOrElse(CellValue.Empty), header, date1904).map(out.bytes)
            case f: CellValue.Formula =>
              XlsbCalculation
                .formulaRecord(f, c.ref, header, formulaContext, date1904)
                .map(out.bytes)
            case _ => writeLiteral(out, c.value, c.col.index0, xf, date1904, c.toA1)
    }

  private def encodeLiteral(
    value: CellValue,
    header: Array[Byte],
    date1904: Boolean,
    location: String,
    cached: Boolean = false
  ): XLResult[Array[Byte]] = boundary:
    if header.length != 8 then
      Left(XLError.InvalidWorkbook("an XLSB Cell header must be eight bytes"))
    else
      // The second word includes all flags as well as the 24-bit style ID.
      val h = ByteBuffer.wrap(header).order(ByteOrder.LITTLE_ENDIAN)
      Right(Biff12Out.encode { out =>
        writeLiteral(out, value, h.getInt(0), h.getInt(4), date1904, location, cached).left
          .foreach(e => break(Left(e)))
      })

  /** Validate before writing directly into the caller's BIFF12 buffer. */
  private[xl] def writeLiteral(
    out: Biff12Out,
    value: CellValue,
    col: Int,
    xf: Int,
    date1904: Boolean,
    location: String = "XLSB cell",
    cached: Boolean = false
  ): XLResult[Unit] =
    def emit(kind: Int, size: Int)(fields: Biff12Out => Unit): XLResult[Unit] =
      out.cellHeader(kind, col, xf, size)
      fields(out)
      Right(())
    value match
      case CellValue.Empty => emit(1, 0)(_ => ())
      case CellValue.Bool(b) => emit(4, 1)(_.byte(if b then 1 else 0))
      case CellValue.Error(e) =>
        errorCodes.get(e).toRight(unsupported(e.toExcel)).flatMap(code => emit(3, 1)(_.byte(code)))
      case CellValue.Number(n) =>
        val number =
          if cached then XlsbNumber.nearest(n, location).map(_.value)
          else XlsbNumber.exact(n, location)
        number.flatMap(d => emit(5, 8)(_.double(d)))
      case CellValue.Text(s) if s.length > 32767 =>
        Left(XLError.InvalidWorkbook(s"$location exceeds 32767 UTF-16 code units"))
      case CellValue.Text(s) => emit(6, 4 + 2 * s.length)(_.wideString(s))
      case CellValue.DateTime(dt) =>
        emit(5, 8)(_.double(CellValue.dateTimeToExcelSerial(dt, date1904)))
      case _: CellValue.Formula => Left(unsupported(s"formula at $location"))
      case _: CellValue.RichText => Left(unsupported(s"rich text at $location"))
