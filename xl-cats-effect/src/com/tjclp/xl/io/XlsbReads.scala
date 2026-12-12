package com.tjclp.xl.io

import java.io.InputStream
import java.nio.file.Path
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{Async, Resource, Sync}
import cats.syntax.all.*
import fs2.Stream

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.streaming.{XlsbSharedStringIndex, XlsbStreamMetadata}
import com.tjclp.xl.io.streaming.{StreamingCellDetails, XlsbRowReader, XlsbSheetRelationships}
import com.tjclp.xl.ooxml.{SharedStrings, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.metadata.{LightMetadata, PreservedSheetInfo, SheetInfo}
import com.tjclp.xl.ooxml.xlsb.XlsbParts
import com.tjclp.xl.ooxml.style.WorkbookStyles

private[io] object XlsbReads:
  private def selected(
    c: XlsbImport.Catalog,
    selector: Either[Int, String]
  ): XLResult[(XlsbParts.Tab, String)] =
    selector match
      case Left(index) =>
        c.worksheets
          .lift(index - 1)
          .toRight(
            XLError.OutOfBounds(
              index.toString,
              s"sheet index must be between 1 and ${c.worksheets.size}"
            )
          )
      case Right(name) =>
        c.worksheets
          .find(_._1.name.value.equalsIgnoreCase(name))
          .toRight(XLError.SheetNotFound(name, c.worksheets.map(_._1.name.value)))

  private def dimension(pkg: XlsbImport.Package, path: String, config: ReaderConfig) =
    pkg.openPart(path).flatMap(in => Using.resource(in)(XlsbRowReader.dimensionOf(path, _, config)))

  def metadata(
    zip: ZipFile,
    config: ReaderConfig,
    includeNames: Boolean = true,
    spillDir: Option[Path] = None
  ): XLResult[LightMetadata] =
    for
      pkg <- XlsbImport.forStream(zip, config)
      c <- pkg.catalog(model = includeNames)
      external <-
        if includeNames then pkg.externalTabs(c) else Right(Map.empty[String, Vector[String]])
      tables <-
        if c.book.tables.names.isEmpty then
          Right(Map.empty[Int, com.tjclp.xl.ooxml.xlsb.XlsbFormula.Table])
        else pkg.tableCatalog(c, spillDir)
      names <- c.book.tables.definitions(c.book.tabs, external, tables)
      sheets <- c.worksheets.traverse { (tab, path) =>
        dimension(pkg, path, config).map(SheetInfo(tab.name, tab.sheetId, tab.visibility, _))
      }
    yield
      val kept = c.tabs.zipWithIndex.flatMap((t, i) =>
        t.kind.map(PreservedSheetInfo(t.tab.name, _, t.tab.visibility.getOrElse("visible"), i + 1))
      )
      LightMetadata(sheets, c.positions.namesToModel(names), c.book.date1904, kept)

  def dimension(zip: ZipFile, index: Int, config: ReaderConfig): XLResult[Option[CellRange]] =
    for
      pkg <- XlsbImport.forStream(zip, config)
      c <- pkg.catalog(model = false)
      tab <- selected(c, Left(index))
      dim <- dimension(pkg, tab._2, config)
    yield dim

  def rows[F[_]: Async](
    zip: ZipFile,
    selector: Either[Int, String],
    range: Option[CellRange],
    config: ReaderConfig,
    cached: Option[Option[SharedStrings]] = None,
    spillDir: Option[Path] = None
  ): Stream[F, RowData] =
    Stream
      .eval(
        Sync[F]
          .blocking {
            for
              pkg <- XlsbImport.forStream(zip, config)
              c <- pkg.catalog(model = true)
              tab <- selected(c, selector)
              // Each table has its own bounded resource below. Skip eager loading of both.
              data <- pkg
                .modelData(c, Some(None), dynamicCache = Some(Map.empty), spillDir = spillDir)
              metadataPath <- c.rels
                .findByType(XmlUtil.relTypeSheetMetadata)
                .traverse(pkg.target(c.main, _))
              sstPath <- c.rels
                .findByType(XmlUtil.relTypeSharedStrings)
                .traverse(pkg.target(c.main, _))
            yield (pkg, tab._2, data.context(c, tab._1), data, metadataPath, sstPath)
          }
          .flatMap(v => Sync[F].fromEither(v.leftMap(XLException(_))))
      )
      .flatMap { (pkg, path, ctx, data, metadataPath, sstPath) =>
        def input(p: String) = Resource.fromAutoCloseable(
          Sync[F]
            .blocking(pkg.openPart(p))
            .flatMap(v => Sync[F].fromEither(v.leftMap(XLException(_))))
        )
        type Lookup = Int => Option[CellValue]
        val lookup: Resource[F, Lookup] = (cached, sstPath) match
          case (Some(table), _) => Resource.pure(i => table.flatMap(t => t(i).map(t.toCellValue)))
          case (_, Some(p)) =>
            XlsbSharedStringIndex
              .load(p, input(p), data.styles.fonts, config, spillDir, data.styles.richRunProperties)
              .map(t => i => t.get(i))
          case _ => Resource.pure(_ => None)
        val metadata = metadataPath.traverse { p =>
          XlsbStreamMetadata.load(p, input(p), config, spillDir, pkg.entry(p).map(_.getSize))
        }
        Stream.resource(metadata.product(lookup)).flatMap { (dynamic, strings) =>
          XlsbRowReader.rows(
            path,
            input(path),
            strings,
            ctx,
            data.styles.fonts,
            data.styles.cellStyles.size,
            config,
            range,
            runProperties = data.styles.richRunProperties,
            spillDir = spillDir,
            metadataLookup = dynamic
          )
        }
      }

  def details[F[_]: Async](
    zip: ZipFile,
    name: String,
    ref: ARef,
    cached: Option[(Option[SharedStrings], WorkbookStyles)],
    config: ReaderConfig,
    dependencies: String => Vector[String],
    spillDir: Option[java.nio.file.Path] = None
  ): F[StreamingCellDetails] =
    def lift[A](f: => XLResult[A]) =
      Sync[F].blocking(f).flatMap(r => Sync[F].fromEither(r.leftMap(XLException(_))))
    for
      objects <- lift {
        for
          pkg <- XlsbImport.forStream(zip, config)
          c <- pkg.catalog(model = true)
          tab <- selected(c, Right(name))
          styles <- cached.fold(pkg.styles(c))(x => Right(x._2))
          relPath = XlsbImport.relsPath(tab._2)
          note <-
            if pkg.entry(relPath).isEmpty then Right(None)
            else
              XlsbSheetRelationships
                .select(pkg, relPath, XmlUtil.relTypeComments, spillDir, firstOnly = true)
                .flatMap(rels =>
                  pkg.optionalPart(tab._2, rels, XmlUtil.relTypeComments)(p =>
                    com.tjclp.xl.io.streaming.XlsbCommentReader
                      .select(pkg, p, ref, styles, spillDir)
                  )
                )
                .map(_.flatten)
        yield (styles, note)
      }
      row <- rows[F](
        zip,
        Right(name),
        Some(CellRange(ref, ref)),
        config,
        cached.map(_._1),
        spillDir
      ).compile.last
    yield
      val value = row.flatMap(_.cells.get(ref.col.index0)).getOrElse(CellValue.Empty)
      val style = row.flatMap(_.cellStyles.get(ref.col.index0)).flatMap(objects._1.styleAt)
      val deps = value match
        case f: CellValue.Formula => dependencies(f.expression)
        case _ => Vector.empty
      StreamingCellDetails(ref, value, style, objects._2, deps)
