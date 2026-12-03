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
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.ooxml.{ContentTypes, PreservedSheetKind}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbStringCompaction}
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
    edits: Map[ARef, Option[Cell]]
  ):
    val ordered = edits.toVector.sortBy((ref, _) => (ref.row.index0, ref.col.index0))
    def formulaChanged: Boolean = edits.exists { (ref, cell) =>
      val old = before.cells.get(ref).map(_.value)
      val next = cell.map(_.value)
      old != next && !XlsbEditedCell.cacheOnly(old, next) && (old.toList ++ next.toList).exists(
        _.isInstanceOf[CellValue.Formula]
      )
    }

  private def changes(path: String, before: Sheet, after: Sheet): XLResult[Delta] =
    if before.copy(cells = after.cells, styleRegistry = after.styleRegistry) != after then
      Left(unsupported(s"worksheet properties on ${after.name.value}"))
    else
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
      if edits.exists((ref, c) =>
          before.cells.get(ref).flatMap(_.hyperlink) != c.flatMap(_.hyperlink)
        )
      then Left(unsupported("editing hyperlink relationships"))
      else Right(Delta(path, before, after, edits))

  private final case class Styles(
    table: WorkbookStyles,
    mapping: Map[(String, ARef), Int],
    parts: Map[String, Array[Byte]]
  )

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
              ((d.path, ref), xf, d.before.cells.get(ref).flatMap(_.styleId).map(_.value), style)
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
              rt.runs.flatMap(_.font)
            }
            .flatten
        )
        .distinct
      plan <-
        if newStyles.isEmpty && fonts.forall(table.fonts.contains) then
          Right(Styles(table, direct, Map.empty))
        else
          source.toRight(unsupported("adding the first workbook style part")).flatMap { (p, b, _) =>
            for
              ext <- XlsbStyles.extend(
                p,
                b,
                newStyles.map((_, _, base, style) => base -> style),
                fonts
              )
              updated <- XlsbStyles.read(p, ext.bytes)
            yield Styles(
              updated,
              direct ++ newStyles.map(_._1).zip(ext.styleIds),
              Map(p -> ext.bytes)
            )
          }
    yield plan

  private def sheetParts(
    pkg: XlsbImport.Package,
    d: Delta,
    styles: Styles,
    context: XlsbFormula.Context,
    date1904: Boolean
  ): XLResult[(Map[String, Array[Byte]], Int)] =
    for
      source <- pkg.part(d.path)
      sheet <- XlsbCellTable.edit(
        d.path,
        source,
        d.before,
        d.after,
        d.edits,
        { (cell, header, r) =>
          val xf = styles.mapping.getOrElse((d.path, cell.ref), 0)
          XlsbEditedCell.encode(
            cell,
            d.before.cells.get(cell.ref),
            r,
            header,
            xf,
            styles.table.fonts,
            styles.table.styleAt(xf).map(_.font),
            context,
            date1904
          )
        }
      )
      rels = XlsbImport.relsPath(d.path)
      indexParts <-
        if Option(pkg.zip.getEntry(rels)).isEmpty then Right(List.empty)
        else
          pkg
            .relationships(rels)
            .flatMap(_.findAllByType(indexRel).toList.traverse { r =>
              for
                p <- pkg.target(d.path, r); oldIndex <- pkg.part(p);
                bytes <- sheet.index(p, oldIndex)
              yield p -> bytes
            })
    yield (indexParts.toMap.updated(d.path, sheet.bytes), sheet.removedSharedRefs)

  private def sharedStringChanges(
    pkg: XlsbImport.Package,
    catalog: XlsbImport.Catalog,
    path: String,
    source: Array[Byte],
    removed: Int,
    edited: Map[String, Array[Byte]]
  ): XLResult[Map[String, Array[Byte]]] =
    XlsbRecordEdits.decrementSst(path, source, removed) match
      case Right(bytes) => Right(Map(path -> bytes))
      case Left(_: XLError.UnsupportedCapability) =>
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

  private def removeChain(
    pkg: XlsbImport.Package,
    catalog: XlsbImport.Catalog
  ): XLResult[(Map[String, Array[Byte]], Set[String])] =
    catalog.rels.findByType(XmlUtil.relTypeCalcChain) match
      case None => Right(Map.empty -> Set.empty)
      case Some(rel) =>
        def without(path: String, tag: String, attr: String, value: String) =
          pkg
            .xmlPart(path)
            .map(root =>
              root
                .copy(child =
                  root.child.filterNot(n => n.label == tag && (n \ s"@$attr").text == value)
                )
                .toString
                .getBytes(StandardCharsets.UTF_8)
            )
        val relPath = XlsbImport.relsPath(catalog.main)
        for
          path <- pkg.target(catalog.main, rel)
          relXml <- without(relPath, "Relationship", "Id", rel.id)
          types <- without("[Content_Types].xml", "Override", "PartName", "/" + path)
        yield Map(relPath -> relXml, "[Content_Types].xml" -> types) -> Set(
          path,
          XlsbImport.relsPath(path)
        )

  def apply(
    temp: Path,
    ctx: SourceContext,
    binary: XlsbSource,
    workbook: Workbook
  ): XLResult[Unit] =
    val original = binary.baseline
    if original.metadata != workbook.metadata || original.activeSheetIndex != workbook.activeSheetIndex ||
      original.sheets.map(_.name) != workbook.sheets.map(_.name)
    then Left(unsupported("workbook structure or properties"))
    else
      val planned = XlsbImport.withPackage(
        temp,
        ReaderConfig(
          maxCompressionRatio = binary.maxCompressionRatio,
          maxUncompressedSize = binary.maxUncompressedSize,
          maxEntryCount = binary.maxEntryCount
        )
      ) { pkg =>
        for
          root <- pkg.relationships("_rels/.rels")
          _ <- Either.cond(
            !root.relationships.exists(_.`type`.endsWith("/digital-signature/origin")),
            (),
            unsupported("re-signing a modified package")
          )
          catalog <- pkg.catalog(model = true)
          external <- pkg.modelData(catalog).map(_.externalTabs)
          dirty = original.sheets.zip(workbook.sheets).filter((a, b) => a != b)
          deltas <- dirty.traverse { (a, b) =>
            ctx.sheetPathMapping
              .get(a.name)
              .toRight(XLError.InvalidWorkbook("lost XLSB worksheet identity"))
              .flatMap(changes(_, a, b))
          }
          byPath = catalog.worksheets.map((tab, path) => path -> tab).toMap
          styles <- planStyles(pkg, catalog, deltas)
          patched <- deltas.traverse(d =>
            byPath
              .get(d.path)
              .toRight(XLError.InvalidWorkbook("missing source tab"))
              .flatMap(tab =>
                sheetParts(
                  pkg,
                  d,
                  styles,
                  catalog.book.context(tab, external),
                  workbook.metadata.date1904
                )
              )
          )
          book <- pkg.part(binary.workbookPart)
          recalc <- XlsbRecordEdits.recalculate(binary.workbookPart, book)
          removed = patched.map(_._2).sum
          sst <-
            if removed == 0 then Right(Map.empty[String, Array[Byte]])
            else
              for
                rel <- catalog.rels
                  .findByType(XmlUtil.relTypeSharedStrings)
                  .toRight(XLError.InvalidWorkbook("missing source shared strings"))
                path <- pkg.target(binary.workbookPart, rel)
                source <- pkg.part(path)
                updated <- sharedStringChanges(
                  pkg,
                  catalog,
                  path,
                  source,
                  removed,
                  patched.iterator.flatMap(_._1).toMap
                )
              yield updated
          chain <-
            if deltas.exists(_.formulaChanged) then removeChain(pkg, catalog)
            else Right(Map.empty[String, Array[Byte]] -> Set.empty[String])
        yield (
          (patched.iterator.flatMap(_._1).toMap ++ sst ++ styles.parts ++ chain._1)
            .updated(binary.workbookPart, recalc),
          chain._2
        )
      }
      planned.map { (replacements, removed) =>
        Using.resource(FileSystems.newFileSystem(temp)) { fs =>
          removed.toVector.sorted.foreach(name => Files.deleteIfExists(fs.getPath("/" + name)))
          replacements.toVector.sortBy(_._1).foreach { (name, bytes) =>
            val path = fs.getPath("/" + name)
            val view = Files.getFileAttributeView(path, classOf[BasicFileAttributeView])
            val previous = view.readAttributes()
            Files.write(path, bytes)
            view.setTimes(previous.lastModifiedTime, previous.lastAccessTime, previous.creationTime)
          }
        }
      }
