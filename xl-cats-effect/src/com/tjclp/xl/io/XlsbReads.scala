package com.tjclp.xl.io

import java.io.InputStream
import java.nio.file.Path
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{Async, Resource, Sync}
import cats.syntax.all.*
import fs2.Stream

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.streaming.{
  HiddenLines,
  WorkbookRows,
  XlsbSharedStringIndex,
  XlsbStreamMetadata
}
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
    yield LightMetadata(sheets, c.positions.namesToModel(names), c.book.date1904, preserved(c))

  private def preserved(c: XlsbImport.Catalog): Vector[PreservedSheetInfo] =
    c.tabs.zipWithIndex.flatMap((t, i) =>
      t.kind.map(PreservedSheetInfo(t.tab.name, _, t.tab.visibility.getOrElse("visible"), i + 1))
    )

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
    val sheet = for
      (pkg, c) <- catalog[F](zip, config)
      // Preserve the single-sheet API's ordering. A bad selector never opens the SST.
      (tab, path) <- Resource.eval(
        Async[F].fromEither(selected(c, selector).leftMap(XLException(_)))
      )
      reader <- prepare[F](pkg, c, cached, spillDir)
    yield reader.read(tab, path, range)
    Stream.resource(sheet).flatten

  private def catalog[F[_]: Async](
    zip: ZipFile,
    config: ReaderConfig
  ): Resource[F, (XlsbImport.Package, XlsbImport.Catalog)] =
    Resource.eval(
      Async[F]
        .blocking(for
          pkg <- XlsbImport.forStream(zip, config)
          c <- pkg.catalog(model = true)
        yield (pkg, c))
        .flatMap(r => Async[F].fromEither(r.leftMap(XLException(_))))
    )

  def workbook[F[_]: Async](
    zip: ZipFile,
    config: ReaderConfig,
    spillDir: Option[Path]
  ): Resource[F, WorkbookRows[F]] =
    for
      (pkg, c) <- catalog[F](zip, config)
      reader <- prepare[F](pkg, c, None, spillDir)
    yield
      val sheets = c.worksheets.map((t, _) => SheetInfo(t.name, t.sheetId, t.visibility, None))
      val byName = c.worksheets.iterator.map(pair => pair._1.name -> pair).toMap
      // The caller resolves each argument to its workbook spelling before scanning.
      def resolve(name: SheetName) =
        Async[F].fromOption(byName.get(name), XLException(XLError.SheetNotFound(name.value)))
      WorkbookRows(
        LightMetadata(sheets, Vector.empty, c.book.date1904, preserved(c)),
        reader.styles,
        name =>
          resolve(name).flatMap { (_, path) =>
            XlsbRowReader
              .dimension(path, input[F](pkg, path), config)
              .flatMap(r => Async[F].fromEither(r.leftMap(XLException(_))))
          },
        (name, range) =>
          Stream.eval(resolve(name)).flatMap { (tab, path) =>
            reader.read(tab, path, range)
          },
        (name, range) =>
          resolve(name).flatMap { (_, path) =>
            input[F](pkg, path).use(in =>
              Async[F]
                .interruptibleMany(HiddenLines.binary(path, in, range, config))
                .flatMap(r => Async[F].fromEither(r.leftMap(XLException(_))))
            )
          }
      )

  private def input[F[_]: Async](pkg: XlsbImport.Package, path: String): Resource[F, InputStream] =
    Resource.fromAutoCloseable(
      Async[F]
        .blocking(pkg.openPart(path))
        .flatMap(r => Async[F].fromEither(r.leftMap(XLException(_))))
    )

  private final case class RowReader[F[_]](
    styles: WorkbookStyles,
    read: (XlsbParts.Tab, String, Option[CellRange]) => Stream[F, RowData]
  )

  /** Workbook resources stay live across sheets. Formula groups and input streams never do. */
  private def prepare[F[_]: Async](
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    cached: Option[Option[SharedStrings]],
    spillDir: Option[Path]
  ): Resource[F, RowReader[F]] =
    val config = pkg.config
    def lift[A](value: XLResult[A]) = Async[F].fromEither(value.leftMap(XLException(_)))
    def part(kind: String) = c.rels.findByType(kind).traverse(pkg.target(c.main, _))
    type Lookup = Int => Option[CellValue]
    def lookup(st: WorkbookStyles, path: Option[String]): Resource[F, Lookup] = (cached, path) match
      case (Some(table), _) => Resource.pure(i => table.flatMap(t => t(i).map(t.toCellValue)))
      case (_, Some(p)) =>
        XlsbSharedStringIndex
          .load(p, input[F](pkg, p), st.fonts, config, spillDir, st.richRunProperties)
          .map(t => i => t.get(i))
      case _ => Resource.pure(_ => None)

    for
      // Both growing indexes have bounded representations below. Skip their in-memory versions.
      data <- Resource.eval(
        Async[F]
          .blocking(
            pkg.modelData(c, Some(None), dynamicCache = Some(Map.empty), spillDir = spillDir)
          )
          .flatMap(lift)
      )
      metadataPath <- Resource.eval(lift(part(XmlUtil.relTypeSheetMetadata)))
      sstPath <- Resource.eval(lift(part(XmlUtil.relTypeSharedStrings)))
      dynamic <- metadataPath.traverse { p =>
        XlsbStreamMetadata.load(p, input[F](pkg, p), config, spillDir, pkg.entry(p).map(_.getSize))
      }
      strings <- lookup(data.styles, sstPath)
    yield RowReader(
      data.styles,
      (tab, path, range) =>
        XlsbRowReader.rows(
          path,
          input[F](pkg, path),
          strings,
          data.context(c, tab),
          data.styles.fonts,
          data.styles.cellStyles.size,
          config,
          range,
          runProperties = data.styles.richRunProperties,
          spillDir = spillDir,
          metadataLookup = dynamic
        )
    )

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
