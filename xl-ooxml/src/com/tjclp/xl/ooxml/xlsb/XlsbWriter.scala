package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream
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
  DocProps,
  Relationship,
  Relationships,
  SharedStrings,
  XlsxWriter,
  XmlUtil
}
import com.tjclp.xl.drawings.Drawing
import com.tjclp.xl.ooxml.drawing.OoxmlDrawing
import com.tjclp.xl.ooxml.worksheet.{HyperlinkEntry, collectHyperlinks}
import com.tjclp.xl.sheets.{CellStore, RangeHyperlinks, Sheet}
import com.tjclp.xl.styles.color.ThemePalette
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

  private[xl] def parts(wb: Workbook): XLResult[Vector[(String, Array[Byte])]] =
    for
      _ <- validateBook(wb)
      strings = SharedStrings.fromWorkbook(wb)
      sst <- stringTable(strings)
      drawings = XlsxWriter.planDrawingWrites(wb, None, wb.sheets.indices.toSet)
      links = wb.sheets.map(s => collectHyperlinks(s))
      worksheets <- wb.sheets.zipWithIndex.traverse { (sheet, index) =>
        worksheet(
          sheet,
          strings,
          wb.metadata.date1904,
          links(index),
          drawings.sheetRelAdditions.get(index)
        )
          .map(b => s"xl/worksheets/sheet${index + 1}.bin" -> b)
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
        val rels = external ++ drawings.sheetRelAdditions.get(index)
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
      val sstRel = sst.map(_ =>
        Relationship(s"rId${paths.size + 1}", XmlUtil.relTypeSharedStrings, "sharedStrings.bin")
      )
      val overrides = paths.map(p => s"/$p" -> sheetType).toMap ++
        Map(s"/$workbookPath" -> workbookType) ++ sst.map(_ => s"/$stringsPath" -> stringsType)
      val types =
        ContentTypes(Map("rels" -> XmlUtil.ctRelationships, "xml" -> "application/xml"), overrides)
          .withDocPropsOverrides(core.isDefined, app.isDefined)
          .withDrawingOverrides(drawings.allPartPaths)
          .withChartOverrides(drawings.allChartPartPaths)
          .withImageDefaults(drawings.imageDefaults)
      Vector(
        "[Content_Types].xml" -> xml(types.toXml),
        "_rels/.rels" -> xml(rootRels.toXml),
        workbookPath -> workbookPart(wb),
        "xl/_rels/workbook.bin.rels" -> xml(Relationships(sheetRels ++ sstRel).toXml)
      ) ++ worksheets ++ worksheetRels ++ drawingParts ++ sst.map(stringsPath -> _) ++ core.map(e =>
        DocProps.corePath -> xml(e)
      ) ++ app.map(e => DocProps.appPath -> xml(e))

  private def validateBook(wb: Workbook): XLResult[Unit] =
    val names = wb.sheets.map(_.name)
    if wb.sourceContext.nonEmpty then Left(unsupported("source package preservation"))
    else if names.isEmpty then Left(XLError.InvalidWorkbook("XLSB requires at least one sheet"))
    else if names.distinctBy(_.value.toLowerCase(Locale.ROOT)).size != names.size then
      Left(XLError.InvalidWorkbook("duplicate XLSB sheet names"))
    else if wb.metadata.sheetStates.keySet.diff(names.toSet).nonEmpty then
      Left(XLError.InvalidWorkbook("sheet state refers to an absent sheet"))
    else if wb.metadata.sheetStates.valuesIterator.flatten.exists(s =>
        s != "hidden" && s != "veryHidden"
      )
    then Left(XLError.InvalidWorkbook("unknown sheet visibility"))
    else if !names
        .lift(wb.activeSheetIndex)
        .exists(n => wb.metadata.sheetStates.get(n).flatten.isEmpty)
    then Left(XLError.InvalidWorkbook("the active XLSB sheet must exist and be visible"))
    else if wb.sheets.exists(_.drawings.exists {
        case Drawing.Preserved(raw) => OoxmlDrawing.hasRelationshipRefs(raw)
        case _ => false
      })
    then Left(unsupported("drawing fragment with unresolved source relationships"))
    else if wb.metadata.definedNames.nonEmpty then Left(unsupported("defined names"))
    else if wb.metadata.calcPr.nonEmpty then Left(unsupported("workbook calculation properties"))
    else if wb.metadata.defaultFont.nonEmpty || wb.metadata.theme != ThemePalette.office then
      Left(unsupported("workbook font or theme"))
    else names.traverse_(n => SheetName(n.value).left.map(XLError.InvalidSheetName(n.value, _)))

  private def workbookPart(wb: Workbook): Array[Byte] = Biff12Out.encode { book =>
    book.record(131) // BrtBeginBook
    book.record(
      153,
      Biff12Out.encode { p =>
        p.int(if wb.metadata.date1904 then 1 else 0)
        p.int(0)
        p.wideString("")
      }
    )
    book.record(135) // BrtBeginBookViews
    book.record(
      158,
      Biff12Out.encode { p =>
        p.int(0)
        p.int(0)
        p.int(16000)
        p.int(9000)
        p.int(600) // tab strip share in thousandths
        p.int(wb.sheets.indexWhere(s => wb.metadata.sheetStates.get(s.name).flatten.isEmpty))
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
    book.record(132)
  }

  private def stringTable(sst: SharedStrings): XLResult[Option[Array[Byte]]] = boundary:
    if sst.uniqueCount == 0 then Right(None)
    else
      val bytes = Biff12Out.encode { out =>
        out.record(
          159,
          Biff12Out.encode { p =>
            p.int(sst.totalCount)
            p.int(sst.uniqueCount)
          }
        )
        sst.strings.foreach {
          case Left(text) if text.length <= 32767 =>
            out.record(
              19,
              Biff12Out.encode { p =>
                p.byte(0)
                p.wideString(text)
              }
            )
          case Left(_) =>
            break(Left(XLError.InvalidWorkbook("XLSB cell text exceeds 32767 UTF-16 code units")))
          case Right(_) => break(Left(unsupported("rich text runs")))
        }
        out.record(160)
      }
      Right(Some(bytes))

  private def writeRange(p: Biff12Out, r: CellRange): Unit =
    p.int(r.rowStart.index0)
    p.int(r.rowEnd.index0)
    p.int(r.colStart.index0)
    p.int(r.colEnd.index0)

  private def worksheet(
    sheet: Sheet,
    sst: SharedStrings,
    date1904: Boolean,
    links: Seq[HyperlinkEntry],
    drawing: Option[Relationship]
  ): XLResult[Array[Byte]] = boundary:
    if sheet.copy(
        cells = CellStore.empty,
        mergedRanges = Set.empty,
        drawings = Vector.empty,
        rangeHyperlinks = RangeHyperlinks.empty
      ) != Sheet(sheet.name)
    then break(Left(unsupported(s"worksheet properties or styles in '${sheet.name.value}'")))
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
      extent.foreach(r => out.record(148, Biff12Out.encode(writeRange(_, r))))
      out.record(145)
      val all = sheet.cells.iterator.buffered
      while all.hasNext do
        val row = all.head.row
        val cells = Vector.newBuilder[Cell]
        while all.hasNext && all.head.row == row do cells += all.next()
        val batch = cells.result()
        val spans = batch.groupBy(_.col.index0 / 1024).toVector.sortBy(_._1)
        out.record(
          0,
          Biff12Out.encode { p =>
            p.int(row.index0)
            p.int(0) // style index
            p.short(300) // default 15-point row, in twips
            p.short(0)
            p.byte(0)
            p.int(spans.size)
            spans.foreach { (_, segment) =>
              p.int(segment(0).col.index0)
              p.int(segment(segment.size - 1).col.index0)
            }
          }
        )
        batch.foreach { c =>
          writeCell(out, c, sst, date1904).left.foreach(e => break(Left(e)))
        }
      out.record(146)
      if sheet.mergedRanges.nonEmpty then
        out.record(177, Biff12Out.encode(_.int(sheet.mergedRanges.size)))
        sheet.mergedRanges.toVector
          .sortBy(r => (r.start.row.index0, r.start.col.index0, r.end.row.index0, r.end.col.index0))
          .foreach { r =>
            out.record(176, Biff12Out.encode(writeRange(_, r)))
          }
        out.record(178)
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
      drawing.foreach(rel => out.record(550, Biff12Out.encode(_.wideString(rel.id))))
      out.record(130)
    })

  private val errorCodes = Map(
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
    if header.length != 8 then
      Left(XLError.InvalidWorkbook("an XLSB Cell header must be eight bytes"))
    else encodeLiteral(value, header, date1904, None, "XLSB cell")

  private def writeCell(
    out: Biff12Out,
    c: Cell,
    sst: SharedStrings,
    date1904: Boolean
  ): XLResult[Unit] =
    if c.styleId.exists(_.value != 0) then Left(unsupported(s"style at ${c.toA1}"))
    else if c.value.isInstanceOf[CellValue.DateTime] then
      Left(unsupported(s"date number format at ${c.toA1}"))
    else
      val header = Biff12Out.encode { p =>
        p.int(c.col.index0)
        p.int(0) // 24-bit style reference and phonetic flag
      }
      encodeLiteral(c.value, header, date1904, Some(sst), c.toA1).map(out.bytes)

  private def encodeLiteral(
    value: CellValue,
    header: Array[Byte],
    date1904: Boolean,
    sst: Option[SharedStrings],
    location: String
  ): XLResult[Array[Byte]] =
    def emit(kind: Int)(fields: Biff12Out => Unit): XLResult[Array[Byte]] =
      Right(
        Biff12Out.encode(
          _.record(
            kind,
            Biff12Out.encode { p =>
              p.bytes(header)
              fields(p)
            }
          )
        )
      )
    value match
      case CellValue.Empty => emit(1)(_ => ())
      case CellValue.Bool(b) => emit(4)(_.byte(if b then 1 else 0))
      case CellValue.Error(e) =>
        errorCodes.get(e).toRight(unsupported(e.toExcel)).flatMap(code => emit(3)(_.byte(code)))
      case CellValue.Number(n) =>
        val d = n.toDouble
        if !d.isFinite || BigDecimal.decimal(d) != n then
          Left(XLError.InvalidWorkbook(s"$location cannot be represented by an XLSB number: $n"))
        else emit(5)(_.double(d))
      case CellValue.Text(s) if s.length > 32767 =>
        Left(XLError.InvalidWorkbook(s"$location exceeds 32767 UTF-16 code units"))
      case CellValue.Text(s) =>
        sst match
          case None => emit(6)(_.wideString(s))
          case Some(table) =>
            table
              .indexOf(s)
              .toRight(XLError.InvalidWorkbook(s"missing shared string at $location"))
              .flatMap(i => emit(7)(_.int(i)))
      case CellValue.DateTime(dt) =>
        emit(5)(_.double(CellValue.dateTimeToExcelSerial(dt, date1904)))
      case _: CellValue.Formula => Left(unsupported(s"formula at $location"))
      case _: CellValue.RichText => Left(unsupported(s"rich text at $location"))
