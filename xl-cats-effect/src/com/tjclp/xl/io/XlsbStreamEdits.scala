package com.tjclp.xl.io

import java.io.{BufferedInputStream, BufferedOutputStream, OutputStream, RandomAccessFile}
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path, StandardCopyOption}
import java.time.LocalDateTime
import java.util.zip.{CheckedOutputStream, CRC32, ZipEntry, ZipFile, ZipOutputStream}
import scala.collection.mutable
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.util.control.NonFatal

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.streaming.{
  DynamicCellIndex,
  StreamingTransform,
  XlsbRawRecords,
  XlsbStreamDescent,
  XlsbStreamIndex,
  XlsbStreamLayouts,
  XlsbStreamMetadata,
  XlsbStreamSheet,
  XlsbStreamSst,
  ZipEntryGuard
}
import com.tjclp.xl.ooxml.{ContentTypes, Relationship, Relationships, SheetRef, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.style.{StyleIndex, WorkbookStyles}
import com.tjclp.xl.ooxml.xlsb.{XlsbFutureSymbols, XlsbParts, XlsbRecordEdits, XlsbStyles, XlsbTabs}
import com.tjclp.xl.sheets.{Sheet, ColumnProperties, RowProperties}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbFormula}
import com.tjclp.xl.styles.{CellStyle, StyleRegistry}
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.units.StyleId

/**
 * File-to-file, source-preserving XLSB mutations. A sheet selector is a tab name or its actual OPC
 * part path. Appended styles occupy virtual IDs starting at the original XF count, and are remapped
 * to the stable indices assigned by the binary style table extender.
 */
private[xl] object XlsbStreamEdits:
  import StreamingTransform.CellPatch
  final case class SheetPatch(
    sheet: String,
    cells: Map[ARef, CellPatch],
    metadata: StreamingTransform.WorksheetMetadata = StreamingTransform.WorksheetMetadata()
  )
  private val binIndexRel = "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex"
  private def ok[A](r: XLResult[A]): A = r.fold(e => throw XLException(e), identity)
  private def invalid(msg: String): Nothing = throw XLException(XLError.InvalidWorkbook(msg))
  private def guard[A](body: => A): XLResult[A] = try Right(body)
  catch
    case e: XLException => Left(e.error)
    case e: ZipEntryGuard.LimitExceeded => Left(e.error)
    case NonFatal(e) => Left(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))
  private def tab(c: XlsbImport.Catalog, name: String): (XlsbParts.Tab, String) =
    c.worksheets
      .find(_._1.name.value.equalsIgnoreCase(name))
      .orElse(c.worksheets.find(_._2 == name))
      .getOrElse(throw XLException(XLError.SheetNotFound(name, c.worksheets.map(_._1.name.value))))
  private def xml(e: scala.xml.Elem) = XmlUtil.compact(e).getBytes(StandardCharsets.UTF_8)
  private def date(): LocalDateTime = LocalDateTime.of(1980, 1, 2, 0, 0)
  private def cols(r: CellRange): Vector[Int] =
    Vector(r.rowStart.index0, r.rowEnd.index0, r.colStart.index0, r.colEnd.index0)

  private def binaryRange(b: Array[Byte]): CellRange =
    val v = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN)
    val r0 = v.getInt(0); val r1 = v.getInt(4); val c0 = v.getInt(8); val c1 = v.getInt(12)
    if r0 < 0 || r0 > r1 || r1 > Row.MaxIndex0 || c0 < 0 || c0 > c1 || c1 > Column.MaxIndex0 then
      invalid("invalid binary cell range")
    CellRange(ARef.from0(c0, r0), ARef.from0(c1, r1))
  private def box(a: CellRange, b: CellRange): CellRange = CellRange(
    ARef.from0(a.colStart.index0.min(b.colStart.index0), a.rowStart.index0.min(b.rowStart.index0)),
    ARef.from0(a.colEnd.index0.max(b.colEnd.index0), a.rowEnd.index0.max(b.rowEnd.index0))
  )

  def mergeContext(
    source: Path,
    sheet: String,
    windows: Vector[CellRange],
    config: ReaderConfig = ReaderConfig.default
  ): XLResult[StreamingTransform.MergeContext] = guard {
    val filled = Set.newBuilder[ARef]; val groups = Vector.newBuilder[CellRange];
    val links = Vector.newBuilder[CellRange]
    if windows.nonEmpty then
      Using.resource(new ZipFile(source.toFile)) { zip =>
        val pkg = ok(XlsbImport.forStream(zip, config));
        val (_, path) = tab(ok(pkg.catalog(model = false)), sheet)
        Using.resource(ok(pkg.openPart(path))) { in =>
          var row = -1; var grid = false; var previous = -1
          new XlsbRawRecords(path, in, config).foreach { f =>
            if f.semantic then
              f.kind match
                case 145 => grid = true
                case 146 => grid = false
                case 0 if grid =>
                  row = ByteBuffer.wrap(f.prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt();
                  previous = -1
                case k
                    if grid && Biff12.cell(k) && windows
                      .exists(r => row >= r.rowStart.index0 && row <= r.rowEnd.index0) =>
                  val col = f.column(previous); previous = col
                  val ref = ARef.from0(col, row);
                  if k != 1 && k != 12 && windows.exists(_.contains(ref)) then filled += ref
                case 426 | 428 | 494 =>
                  val r = binaryRange(f.prefix(16))
                  if windows.exists(_.intersects(r)) then {
                    if f.kind == 494 then links += r else groups += r
                  }
                case _ => ()
            f.skip()
          }
        }
      }
    StreamingTransform.MergeContext(filled.result(), groups.result(), links.result())
  }

  def dynamicSpills(
    source: Path,
    sheet: String,
    windows: Vector[CellRange],
    config: ReaderConfig = ReaderConfig.default,
    spillDir: Option[Path] = None
  ): XLResult[Vector[(ARef, CellRange, String)]] = guard {
    val groups = Vector.newBuilder[(ARef, CellRange, String)]
    if windows.nonEmpty then
      Using.resources(new ZipFile(source.toFile), new DynamicCellIndex(spillDir)) { (zip, meta) =>
        val pkg = ok(XlsbImport.forStream(zip, config))
        val c = ok(pkg.catalog(model = true))
        val (t, path) = tab(c, sheet)
        c.rels.findByType(XmlUtil.relTypeSheetMetadata).foreach { rel =>
          val p = ok(pkg.target(c.main, rel))
          Using.resource(ok(pkg.openPart(p))) { in =>
            XlsbStreamMetadata.build(p, in, config, meta, pkg.entry(p).map(_.getSize))
          }
        }
        if !meta.isEmpty then
          val context = c.book.context(t, ok(pkg.externalTabs(c)))
          Using.resource(ok(pkg.openPart(path))) { in =>
            var dynamic = false; var master = false; var grid = false
            new XlsbRawRecords(path, in, config).foreach { f =>
              if f.semantic then
                f.kind match
                  case 145 => grid = true
                  case 146 => grid = false
                  case 49 if grid =>
                    val cm = ByteBuffer.wrap(f.prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt()
                    dynamic = meta.get(cm).nonEmpty
                  case k if grid && Biff12.cell(k) =>
                    master = dynamic && k >= 8 && k <= 11; dynamic = false
                  case 426 if grid && master =>
                    val r = binaryRange(f.prefix(16))
                    if windows.exists(_.intersects(r)) then
                      f.prefix(1)
                      ok(XlsbFormula.decode(f.data(), r.start, context)) match
                        case XlsbFormula.Decoded.Expression(text, _) =>
                          groups += ((r.start, r, text))
                        case _ =>
                          throw XLException(
                            XLError.UnsupportedCapability(
                              "inspect dynamic spill",
                              "unmodeled binary formula",
                              s"preserve the group at ${r.start.toA1}"
                            )
                          )
                    master = false
                  case _ => ()
              f.skip()
            }
          }
      }
    groups.result()
  }

  final case class Layout(
    columns: Map[Column, ColumnProperties],
    rows: Map[Row, RowProperties],
    merges: Set[CellRange]
  )

  /**
   * Metadata needed by CLI column/row/merge planning. Cell bodies and unrelated merged ranges are
   * never materialized; requested row headers use the shared layout reader.
   */
  def scanLayout(
    source: Path,
    sheet: String,
    columns: Boolean,
    rows: Set[Row],
    mergeWindows: Vector[CellRange] = Vector.empty,
    config: ReaderConfig = ReaderConfig.default,
    allMerges: Boolean = false
  ): XLResult[Layout] = guard {
    Using.resource(new ZipFile(source.toFile)) { z =>
      val pkg = ok(XlsbImport.forStream(z, config))
      val catalog = ok(pkg.catalog(model = false))
      val (info, path) = tab(catalog, sheet)
      var merges = Set.empty[CellRange]
      var expanded = mergeWindows
      var reconsider = false
      def consider(r: CellRange): Unit = {
        if allMerges then merges += r
        else
          expanded = expanded.map { window =>
            if window.intersects(r) then {
              merges += r; val larger = box(window, r); if larger != window then reconsider = true;
              larger
            } else window
          }
      }
      def ints(b: Array[Byte]) = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN)
      val small = com.tjclp.xl.ooxml.xlsb.Biff12Out.encode { buffered =>
        buffered.record(129)
        Using.resource(ok(pkg.openPart(path))) { in =>
          new XlsbRawRecords(path, in, config).foreach { f =>
            if !f.semantic then f.skip()
            else
              f.kind match
                case 60 if columns =>
                  val b = f.prefix(18); f.skip(); buffered.record(60, b)
                case 0 if rows.nonEmpty =>
                  val first = f.prefix(4); val row = ints(first).getInt()
                  if rows(Row.from0(row)) then
                    val bits = f.prefix(9);
                    buffered.record(0, first ++ bits ++ Array.fill[Byte](4)(0))
                  f.skip()
                case 176 if mergeWindows.nonEmpty || allMerges =>
                  val b = ints(f.prefix(16)); f.skip()
                  val range = CellRange(
                    ARef.from0(b.getInt(8), b.getInt(0)),
                    ARef.from0(b.getInt(12), b.getInt(4))
                  )
                  consider(range)
                case _ => f.skip()
          }
        }
        buffered.record(130)
      }
      // A row or column header names a cell XF, which the layout reader checks against the
      // sheet's style table: give it the file's, so a styled row or column reads (GH-1002)
      val xfs =
        if columns || rows.nonEmpty then ok(pkg.styles(catalog)).cellStyles
        else Vector.empty
      val shell = Sheet(info.name).copy(styleRegistry =
        StyleRegistry(styles = if xfs.isEmpty then Vector(CellStyle.default) else xfs)
      )
      val s = ok(com.tjclp.xl.ooxml.xlsb.XlsbSheetLayout.read(path, small, shell))
      while reconsider do
        reconsider = false
        Using.resource(ok(pkg.openPart(path))) { in =>
          new XlsbRawRecords(path, in, config).foreach { f =>
            if f.semantic && f.kind == 176 then consider(binaryRange(f.prefix(16)))
            f.skip()
          }
        }
      Layout(s.columnProperties, s.rowProperties, merges)
    }
  }

  def scanStyles(
    source: Path,
    sheet: String,
    refs: Set[ARef],
    config: ReaderConfig = ReaderConfig.default
  ): XLResult[Map[ARef, Int]] = guard {
    if refs.isEmpty then Map.empty
    else
      Using.resource(new ZipFile(source.toFile)) { z =>
        val pkg = ok(XlsbImport.forStream(z, config));
        val (_, p) = tab(ok(pkg.catalog(model = false)), sheet)
        val targets = refs.groupBy(_.row.index0)
        Using.resource(ok(pkg.openPart(p))) { in =>
          val result = Map.newBuilder[ARef, Int]; var row = -1; var grid = false; var previous = -1
          new XlsbRawRecords(p, in, config).foreach { r =>
            if r.semantic && r.kind == 145 then { grid = true; r.skip() }
            else if r.semantic && r.kind == 146 then { grid = false; r.skip() }
            else if r.semantic && grid && r.kind == 0 then
              row = ByteBuffer.wrap(r.prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt(0);
              previous = -1; r.skip()
            else if r.semantic && grid && targets.contains(row) && Biff12.cell(r.kind) then
              val col = r.column(previous); previous = col
              val ref = ARef.from0(col, row)
              val style =
                ByteBuffer.wrap(r.prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt(0) & 0xffffff
              if refs(ref) then result += ref -> style
              r.skip()
            else r.skip()
          }
          result.result()
        }
      }
  }

  def apply(
    source: Path,
    dest: Path,
    sheets: Vector[SheetPatch],
    appendStyles: Vector[(Option[Int], CellStyle)] = Vector.empty,
    config: ReaderConfig = ReaderConfig.default,
    spillDir: Option[Path] = None
  ): XLResult[Unit] =
    XlsbFiles.atomicWrite(dest) { temp =>
      guard {
        if sheets.forall(p => p.cells.isEmpty && p.metadata.isEmpty) && appendStyles.isEmpty then
          Files.copy(source, temp, StandardCopyOption.REPLACE_EXISTING); ()
        else
          val spills = mutable.ArrayBuffer.empty[Path]
          def spill(): Path =
            val p = spillDir.fold(Files.createTempFile("xl-biff-edit-", ".tmp"))(d =>
              Files.createTempFile(d, "xl-biff-edit-", ".tmp")
            );
            spills += p; p
          try
            Using.resource(new ZipFile(source.toFile)) { z =>
              val pkg = ok(XlsbImport.forStream(z, config)); val c = ok(pkg.catalog(model = true))
              if c.root.relationships.exists(_.`type`.endsWith("/digital-signature/origin")) then
                invalid("editing would invalidate the source package signature")
              val requested = sheets
                .filter(p => p.cells.nonEmpty || !p.metadata.isEmpty)
                .map(p => tab(c, p.sheet) -> p)
              if requested.distinctBy(_._1._2).size != requested.size then
                invalid("duplicate XLSB sheet patch")
              if requested.exists(
                  _._2.cells.keys.exists(r =>
                    r.col.index0 < 0 || r.col.index0 > Column.MaxIndex0 || r.row.index0 < 0 || r.row.index0 > Row.MaxIndex0
                  )
                )
              then invalid("patch outside the worksheet grid")
              val replacements = mutable.Map.empty[String, Path];
              val drops = mutable.Set.empty[String]
              def bytes(p: String, raw: Array[Byte]): Unit = {
                val f = spill(); Files.write(f, raw); replacements.update(pkg.physicalName(p), f)
              }
              var rels = c.rels
              var types = ok(
                ContentTypes
                  .fromXml(ok(pkg.xmlPart("[Content_Types].xml")))
                  .left
                  .map(XLError.ParseError("[Content_Types].xml", _))
              )
              var typesChanged = false
              val srcStyles = ok(pkg.styles(c))
              val knownFonts = ok(
                pkg.optionalPart(c.main, c.rels, XmlUtil.relTypeStyles)(p =>
                  pkg
                    .openPart(p)
                    .map(in =>
                      Using.resource(in)(stream => XlsbStreamDescent.known(p, stream, config))
                    )
                )
              ).contains(true)

              val runFonts = requested
                .flatMap(_._2.cells.values)
                .flatMap {
                  case CellPatch.SetValue(CellValue.RichText(rt), _) => rt.runs.flatMap(_.font)
                  case CellPatch.SetStyleAndValue(_, CellValue.RichText(rt)) =>
                    rt.runs.flatMap(_.font)
                  case _ => Vector.empty
                }
                .distinct
              val (styles, added) =
                if appendStyles.isEmpty && runFonts.forall(srcStyles.fonts.contains) then
                  (srcStyles, Vector.empty[Int])
                else
                  val sourceStyle =
                    rels.findByType(XmlUtil.relTypeStyles).map(r => ok(pkg.target(c.main, r)))
                  val p = sourceStyle.getOrElse {
                    val near = c.main.take(c.main.lastIndexOf('/') + 1)
                    val part = Iterator
                      .from(1)
                      .map(i => near + (if i == 1 then "styles.bin" else s"styles$i.bin"))
                      .find(n => pkg.entry(n).isEmpty)
                      .getOrElse(invalid("no available style part"))
                    val rel = Relationship(
                      s"rId${Relationships.maxNumericId(rels.relationships) + 1}",
                      XmlUtil.relTypeStyles,
                      "/" + part
                    )
                    rels = Relationships(rels.relationships :+ rel);
                    types = types.copy(overrides =
                      types.overrides.updated("/" + part, "application/vnd.ms-excel.styles")
                    );
                    typesChanged = true; part
                  }
                  val start = sourceStyle.fold(
                    ok(
                      XlsbStyles.write(
                        StyleIndex.fromStyles(
                          Vector(CellStyle.default),
                          Map(CellStyle.default.canonicalKey -> StyleId(0)),
                          Font.default
                        )
                      )
                    )
                  )(n => ok(pkg.part(n)))
                  val ext = ok(XlsbStyles.extend(p, start, appendStyles, runFonts))
                  bytes(p, ext.bytes); ok(XlsbStyles.read(p, ext.bytes)) -> ext.styleIds
              def xf(id: Int): Int =
                if id >= 0 && id < srcStyles.cellStyles.size then id
                else
                  added
                    .lift(id - srcStyles.cellStyles.size)
                    .getOrElse(invalid(s"unknown cell style $id"))
              val formulas = requested.flatMap { case ((tab, _), patch) =>
                val scope = c.book.tabs.indexWhere(_.relId == tab.relId)
                patch.cells.values.collect {
                  case CellPatch.SetValue(f: CellValue.Formula, _) => scope -> f.expression
                  case CellPatch.SetStyleAndValue(_, f: CellValue.Formula) => scope -> f.expression
                }
              }
              val rawBook = ok(pkg.part(c.main))
              val (bookBytes, book) =
                if formulas.isEmpty then rawBook -> c.book
                else
                  val slots = c.tabs.zipWithIndex.map { (t, i) =>
                    val b = t.tab;
                    XlsbTabs.Slot(Some(i), SheetRef(b.name, b.sheetId, b.relId, b.visibility))
                  }
                  val linked = ok(
                    XlsbTabs
                      .rewrite(c.main, rawBook, c.book, slots, c.book.activeTab, ensureSelf = true)
                  )
                  ok(XlsbFutureSymbols.appendScoped(c.main, linked, formulas, c.book.tables.linked))
              val extTabs =
                if formulas.nonEmpty then ok(pkg.externalTabs(c))
                else Map.empty[String, Vector[String]]
              var removeSst = 0; var changeValues = false; var changeFormulas = false
              requested.foreach { case ((tab, path), patch) =>
                val staged = spill()
                val mergePlan =
                  if patch.metadata.addMerges.nonEmpty || patch.metadata.removeMerges.nonEmpty then
                    Using.resource(ok(pkg.openPart(path)))(in =>
                      XlsbStreamLayouts.planMerges(path, in, patch.metadata, config)
                    )
                  else XlsbStreamLayouts.noMerges
                val metrics =
                  if knownFonts then
                    Using.resource(ok(pkg.openPart(path)))(in =>
                      XlsbStreamDescent.scan(path, in, srcStyles, config)
                    )
                  else XlsbStreamDescent.none
                val res = Using.resource(ok(pkg.openPart(path))) { in =>
                  Using.resource(new BufferedOutputStream(Files.newOutputStream(staged))) { out =>
                    XlsbStreamSheet.write(
                      path,
                      in,
                      out,
                      patch,
                      tab.name,
                      styles,
                      xf,
                      book.context(tab, extTabs),
                      book.date1904,
                      config,
                      mergePlan,
                      metrics
                    )
                  }
                }
                val rp = XlsbImport.relsPath(path)
                val indexes =
                  if pkg.entry(rp).isDefined then
                    ok(pkg.relationships(rp))
                      .findAllByType(binIndexRel)
                      .map(r => ok(pkg.target(path, r)))
                  else Seq.empty
                if indexes.nonEmpty || res.occupancyChanged then
                  val index = spill()
                  val scan = Using.resource(Files.newInputStream(staged)) { in =>
                    Using.resource(new BufferedOutputStream(Files.newOutputStream(index))) { out =>
                      XlsbStreamIndex.scan(path, in, out, config)
                    }
                  }
                  indexes.foreach(p => replacements.update(p, index))
                  if res.occupancyChanged then
                    scan.dimensionAt.foreach { at =>
                      Using.resource(new RandomAccessFile(staged.toFile, "rw")) { file =>
                        file.seek(at);
                        val b = ByteBuffer.allocate(16).order(ByteOrder.LITTLE_ENDIAN)
                        scan.dimension.fold(Vector(0, 0, 0, 0))(cols).foreach(b.putInt);
                        file.write(b.array())
                      }
                    }
                replacements.update(path, staged)
                removeSst += res.removedSharedReferences; changeValues ||= res.valuesChanged;
                changeFormulas ||= res.formulasChanged
              }
              if changeValues then bytes(c.main, ok(XlsbRecordEdits.recalculate(c.main, bookBytes)))
              if changeFormulas then
                val chains = rels.findAllByType(XmlUtil.relTypeCalcChain)
                chains.foreach { r =>
                  val p = ok(pkg.target(c.main, r)); drops += p;
                  drops += pkg.physicalName(XlsbImport.relsPath(p))
                }
                if chains.nonEmpty then
                  rels = Relationships(
                    rels.relationships.filterNot(_.`type` == XmlUtil.relTypeCalcChain)
                  )
                  types = types.withoutParts(drops.toSet); typesChanged = true
              if rels != c.rels then bytes(XlsbImport.relsPath(c.main), xml(rels.toXml))
              if typesChanged then bytes("[Content_Types].xml", xml(types.toXml))
              replacements ++= XlsbStreamSst.reconcile(
                pkg,
                c,
                replacements.toMap,
                removeSst,
                config,
                spill
              )
              Using.resource(
                new ZipOutputStream(new BufferedOutputStream(Files.newOutputStream(temp)))
              ) { out =>
                Option(z.getComment).foreach(out.setComment)
                def emit(p: String, old: Option[ZipEntry]): Unit =
                  val e = new ZipEntry(p)
                  e.setMethod(old.fold(ZipEntry.DEFLATED)(_.getMethod))
                  e.setTimeLocal(
                    old
                      .flatMap(v => scala.util.Try(v.getTimeLocal).toOption.flatMap(Option(_)))
                      .getOrElse(date())
                  )
                  old.flatMap(v => Option(v.getComment)).foreach(e.setComment)
                  // java.util.zip regenerates the ZIP64 size/offset metadata for its new archive.
                  old.flatMap(v => Option(v.getExtra)).foreach { raw =>
                    val extra = new java.io.ByteArrayOutputStream(raw.length)
                    var offset = 0
                    while offset + 4 <= raw.length do
                      val id = (raw(offset) & 255) | ((raw(offset + 1) & 255) << 8)
                      val n = (raw(offset + 2) & 255) | ((raw(offset + 3) & 255) << 8)
                      if n > raw.length - offset - 4 then invalid(s"invalid ZIP extra field in $p")
                      if id != 1 then extra.write(raw, offset, n + 4)
                      offset += n + 4
                    if offset != raw.length then invalid(s"truncated ZIP extra field in $p")
                    if extra.size() > 0 then e.setExtra(extra.toByteArray)
                  }
                  val prepared = replacements.get(p)
                  if e.getMethod == ZipEntry.STORED then
                    prepared match
                      case Some(f) =>
                        val crc = new CRC32;
                        Files.copy(
                          f,
                          new CheckedOutputStream(OutputStream.nullOutputStream(), crc)
                        );
                        e.setCrc(crc.getValue); e.setSize(Files.size(f))
                      case None => old.foreach(v => { e.setCrc(v.getCrc); e.setSize(v.getSize) })
                  out.putNextEntry(e)
                  prepared match
                    case Some(f) => Files.copy(f, out)
                    // An untouched part is only copied, never parsed: like the XLSX transformer,
                    // copy it without the size and ratio limits that guard parsed parts.
                    case None =>
                      old.foreach(v => Using.resource(z.getInputStream(v))(_.transferTo(out)))
                  out.closeEntry()
                z.entries().asScala.foreach(e => if !drops(e.getName) then emit(e.getName, Some(e)))
                replacements.keysIterator
                  .filter(n => pkg.entry(n).isEmpty)
                  .toVector
                  .sorted
                  .foreach(n => emit(n, None))
              }
            }
          finally spills.reverseIterator.foreach(Files.deleteIfExists)
      }
    }
