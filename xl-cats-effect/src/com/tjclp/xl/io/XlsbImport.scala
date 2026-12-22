package com.tjclp.xl.io

import java.io.{ByteArrayInputStream, InputStream}
import java.net.URI
import java.nio.file.Path
import java.util.zip.{ZipException, ZipFile}

import scala.jdk.CollectionConverters.*
import scala.util.{Try, Using}

import cats.syntax.all.*

import com.tjclp.xl.ooxml.OpcPartName
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.context.{SourceContext, SourceContent, XlsbSource}
import com.tjclp.xl.cells.{ArrayMode, CellValue}
import com.tjclp.xl.ooxml.{SSTEntry, SharedStrings}
import com.tjclp.xl.io.streaming.{XlsbSheetRelationships, XlsbTableCatalog}
import com.tjclp.xl.ooxml.xlsb.{
  XlsbDynamicMetadata,
  XlsbConditionalFormats,
  XlsbValidations,
  XlsbDxfs
}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.io.streaming.ZipEntryGuard
import com.tjclp.xl.ooxml.{
  Relationship,
  Relationships,
  PartManifestBuilder,
  SheetKinds,
  XmlSecurity,
  XmlUtil
}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{
  Biff12,
  XlsbObjectReader,
  XlsbFormula,
  XlsbParts,
  XlsbFormulaTables,
  XlsbRichString,
  XlsbSheetLayout,
  XlsbStyles
}
import com.tjclp.xl.ooxml.{DocProps, PreservedSheetKind, SourceSheetIndex, ThemeParser, XlsxReader}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.styles.color.ThemePalette
import com.tjclp.xl.workbooks.{Workbook, WorkbookMetadata}

/** ZIP I/O boundary for the experimental, in-memory BIFF12 values importer. */
private[io] object XlsbImport:
  def read(path: Path, config: ReaderConfig): XLResult[Workbook] =
    withPackage(path, config)(_.readWorkbook(preserve = false).map(_.workbook))

  private[io] final case class TabPart(
    tab: XlsbParts.Tab,
    path: Option[String],
    kind: Option[PreservedSheetKind]
  )
  private[io] final case class Catalog(
    main: String,
    book: XlsbParts.Book,
    root: Relationships,
    rels: Relationships,
    tabs: Vector[TabPart]
  ):
    val worksheets: Vector[(XlsbParts.Tab, String)] = tabs.collect {
      case TabPart(t, Some(path), None) => t -> path
    }
    val positions = SourceSheetIndex(tabs.map(_.kind.isEmpty))
  private[io] final case class ModelData(
    styles: WorkbookStyles,
    sst: Option[SharedStrings],
    dynamic: Map[Int, ArrayMode.Dynamic],
    externalTabs: Map[String, Vector[String]],
    tables: Map[Int, XlsbFormula.Table],
    contexts: XlsbFormulaTables.Contexts
  ):
    /** The workbook's name and XTI dictionaries are built once and shared by every tab and read. */
    def context(tab: XlsbParts.Tab): XlsbFormula.Context =
      contexts.of(tab).copy(tables = tables, currentSheet = Some(tab.name.value))

    lazy val strings = sst.fold(Vector.empty[CellValue])(t => t.strings.map(t.toCellValue))
    lazy val registry = XlsxReader.buildStyleRegistry(styles)._1
    def rich(r: Biff12.Record, offset: Int, limit: Int): XLResult[CellValue] =
      XlsbRichString.read(r, offset, styles.fonts, limit, styles.richRunProperties).map(_.value)

  private final case class Loaded(
    workbook: Workbook,
    workbookPart: String,
    sheetPaths: Map[SheetName, String],
    preservedTabs: Set[SheetName],
    syntax: Option[com.tjclp.xl.context.XlsbAxisFormulaSyntax]
  )

  /** Parse exactly the archive that is fingerprinted, even if the source pathname changes. */
  def readPreserving(path: Path, config: ReaderConfig): XLResult[Workbook] =
    XlsbFiles.withSnapshot(path) { (snapshot, fingerprint) =>
      withPackage(snapshot, config) { pkg =>
        pkg.readWorkbook(preserve = true).map { loaded =>
          val ctx = SourceContext.fromFile(
            path.toAbsolutePath.normalize,
            pkg.manifest,
            fingerprint,
            sheetPathMapping = loaded.sheetPaths
          )
          val baseline = loaded.workbook.copy(sheets = loaded.workbook.sheets.map { sheet =>
            loaded.sheetPaths.get(sheet.name).fold(sheet) { part =>
              sheet.copy(cells =
                sheet.cells
                  .withGridTrace(
                    Some(
                      com.tjclp.xl.context.XlsbGridTrace(fingerprint, part, syntax = loaded.syntax)
                    )
                  )
              )
            }
          })
          baseline.copy(sourceContext =
            Some(
              ctx.copy(
                preservedSheetNames = loaded.preservedTabs,
                content = SourceContent
                  .Xlsb(
                    ctx.content.physical,
                    XlsbSource(
                      loaded.workbookPart,
                      baseline,
                      config.maxCompressionRatio,
                      config.maxUncompressedSize,
                      config.maxEntryCount
                    )
                  )
              )
            )
          )
        }
      }
    }

  private[io] def withPackage[A](path: Path, config: ReaderConfig)(
    f: Package => XLResult[A]
  ): XLResult[A] =
    Using(new ZipFile(path.toFile)) { zip =>
      for
        _ <- validateArchive(zip, config)
        wb <- f(new Package(zip, config))
      yield wb
    }.toEither.left.map {
      case e: ZipEntryGuard.LimitExceeded => e.error
      case _: ZipException => XLError.InvalidWorkbook("expected an unencrypted XLSB ZIP package")
      case e => XLError.IOError(Option(e.getMessage).getOrElse(e.toString))
    }.flatten

  /** Streaming limits apply to consumed parts. Unrelated worksheet sizes are immaterial. */
  def forStream(zip: ZipFile, config: ReaderConfig): XLResult[Package] =
    validateArchive(zip, config.copy(maxUncompressedSize = 0L)).map(_ => new Package(zip, config))

  private def validateArchive(zip: ZipFile, config: ReaderConfig): XLResult[Unit] =
    if config.maxEntryCount > 0 && zip.size() > config.maxEntryCount then
      Left(XLError.SecurityError(s"XLSB archive exceeds entry limit ${config.maxEntryCount}"))
    else
      val entries = zip.entries().asScala.toVector
      if entries.distinctBy(e => OpcPartName.key(e.getName)).size != entries.size then
        Left(XLError.InvalidWorkbook("duplicate XLSB ZIP part name"))
      else if config.maxUncompressedSize > 0 && entries.iterator
          .map(e => BigInt(e.getSize))
          .sum > config.maxUncompressedSize
      then
        Left(
          XLError.SecurityError(
            s"XLSB archive exceeds uncompressed size limit ${config.maxUncompressedSize}"
          )
        )
      else Right(())

  private[io] final class Package(val zip: ZipFile, val config: ReaderConfig):
    def stringLimit: Int = config.maxStringLength
    private lazy val names: Map[String, java.util.zip.ZipEntry] = zip
      .entries()
      .asScala
      .map(e => OpcPartName.key(e.getName) -> e)
      .toMap

    def entry(path: String): Option[java.util.zip.ZipEntry] =
      Option(zip.getEntry(path)).orElse(names.get(OpcPartName.key(path)))

    def physicalName(path: String): String = entry(path).fold(path)(_.getName)

    def manifest = zip
      .entries()
      .asScala
      .foldLeft(PartManifestBuilder.empty) { (builder, e) =>
        builder.recordZipMetadata(e.getName, e.getSize, e.getCompressedSize, e.getCrc, e.getMethod)
      }
      .build()

    def part(path: String): XLResult[Array[Byte]] =
      Try(readPart(path)).toEither.left.map {
        case e: ZipEntryGuard.LimitExceeded => e.error
        case e => XLError.IOError(Option(e.getMessage).getOrElse(e.toString))
      }.flatten

    private def readPart(path: String): XLResult[Array[Byte]] =
      entry(path).toRight(XLError.ParseError(path, "missing XLSB part")).flatMap { entry =>
        val size = entry.getSize
        if size < 0 || size >= Int.MaxValue then
          Left(XLError.InvalidWorkbook(s"invalid in-memory part size for $path"))
        else
          Using.resource(ZipEntryGuard.open(zip, entry, config)) { in =>
            val bytes = in.readNBytes(size.toInt + 1)
            Either.cond(
              bytes.length.toLong == size,
              bytes,
              XLError.ParseError(path, "ZIP size mismatch")
            )
          }
      }

    def openPart(path: String): XLResult[InputStream] =
      entry(path)
        .toRight(XLError.ParseError(path, "missing XLSB part"))
        .map(entry => ZipEntryGuard.open(zip, entry, config))

    def xmlPart(path: String): XLResult[scala.xml.Elem] = part(path).flatMap(xmlBytes(path, _))

    def xmlBytes(path: String, bytes: Array[Byte]): XLResult[scala.xml.Elem] =
      Try {
        val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
        scala.xml.XML.withSAXParser(parser).load(new ByteArrayInputStream(bytes))
      }.toEither.left.map(e => XLError.ParseError(path, e.toString))

    def relationships(path: String): XLResult[Relationships] =
      for
        xml <- xmlPart(path)
        rels <- Relationships.fromXml(xml).left.map(XLError.ParseError(path, _))
        _ <- Either.cond(
          rels.relationships.distinctBy(_.id).size == rels.relationships.size,
          (),
          XLError.ParseError(path, "duplicate relationship ID")
        )
      yield rels

    /** Resolve inside the ZIP only. A leading slash names an absolute package part. */
    def target(owner: String, rel: Relationship): XLResult[String] =
      val path = for
        _ <- Option.when(rel.targetMode.forall(_ == "Internal") && rel.target.nonEmpty)(())
        base <- Try(new URI("/" + owner)).toOption
        resolved <- Try(base.resolve(rel.target).normalize()).toOption
        if !resolved.isAbsolute && Option(resolved.getAuthority).isEmpty
        if Option(resolved.getQuery).isEmpty && Option(resolved.getFragment).isEmpty
        raw <- Option(resolved.getRawPath)
        if raw.startsWith("/") && !raw.startsWith("/../") && raw != "/.."
      yield physicalName(raw.drop(1))
      path.toRight(
        XLError.ParseError(owner, s"invalid internal relationship target '${rel.target}'")
      )

    def optionalPart[A](owner: String, rels: Relationships, kind: String)(
      read: String => XLResult[A]
    ): XLResult[Option[A]] =
      rels.findByType(kind).traverse(rel => target(owner, rel).flatMap(read))

    def catalog(model: Boolean): XLResult[Catalog] =
      for
        root <- relationships("_rels/.rels")
        main <- root
          .findByType(XmlUtil.relTypeOfficeDocument)
          .toRight(XLError.InvalidWorkbook("missing workbook relationship"))
        path <- target("", main)
        bytes <- part(path)
        rawBook <- XlsbParts.workbook(path, bytes, model)
        rels <- relationships(relsPath(path))
        linked <-
          if model then linkedNames(path, rels)
          else Right(Map.empty[String, com.tjclp.xl.ooxml.xlsb.XlsbExternalNames.Symbols])
        book = rawBook.copy(tables = rawBook.tables.copy(linked = linked))
        byId = rels.relationships.iterator.map(r => r.id -> r).toMap
        tabs <- book.tabs.traverse { tab =>
          if tab.isModuleSheet then Right(TabPart(tab, None, Some(PreservedSheetKind.Module)))
          else
            for
              rel <- byId
                .get(tab.relId)
                .toRight(XLError.ParseError(path, s"missing sheet relationship ${tab.relId}"))
              kind = SheetKinds.preservedKind(rel.`type`)
              _ <- Either.cond(
                rel.`type` == XmlUtil.relTypeWorksheet || kind.nonEmpty,
                (),
                XLError.InvalidWorkbook(
                  s"unsupported sheet relationship ${rel.`type`} for ${tab.name.value}"
                )
              )
              sheetPath <- target(path, rel)
              _ <- Either.cond(
                entry(sheetPath).nonEmpty,
                (),
                XLError.ParseError(sheetPath, "missing sheet part")
              )
            yield TabPart(tab, Some(sheetPath), kind)
        }
        paths = tabs.flatMap(_.path)
        _ <- Either.cond(
          paths.distinct.size == paths.size,
          (),
          XLError.InvalidWorkbook("duplicate XLSB worksheet target")
        )
      yield Catalog(path, book, root, rels, tabs)

    def styles(c: Catalog): XLResult[WorkbookStyles] =
      optionalPart(c.main, c.rels, XmlUtil.relTypeStyles)(p =>
        part(p).flatMap(XlsbStyles.read(p, _))
      )
        .map(_.getOrElse(WorkbookStyles.default))

    def sharedStrings(c: Catalog, st: WorkbookStyles): XLResult[Option[SharedStrings]] =
      optionalPart(c.main, c.rels, XmlUtil.relTypeSharedStrings) { p =>
        part(p).flatMap { bytes =>
          Biff12
            .fold(p, bytes, 159, 160, (0, Vector.empty[SSTEntry])) { (state, r) =>
              r.kind match
                case 159 => r.int(0).map(total => total -> state._2)
                case 19 =>
                  XlsbRichString
                    .read(r, 0, st.fonts, config.maxStringLength, st.richRunProperties)
                    .flatMap { v =>
                      v.value match
                        case CellValue.Text(t) => Right(state._1 -> (state._2 :+ Left(t)))
                        case CellValue.RichText(t) => Right(state._1 -> (state._2 :+ Right(t)))
                        case _ => Left(r.invalid("invalid string table item"))
                    }
                case _ => Right(state)
            }
            .map((total, entries) => SharedStrings.fromDedupedEntries(entries, total))
        }
      }

    private def linkedNames(
      main: String,
      rels: Relationships
    ): XLResult[Map[String, com.tjclp.xl.ooxml.xlsb.XlsbExternalNames.Symbols]] =
      rels
        .findAllByType(XmlUtil.relTypeExternalLink)
        .toVector
        .traverse { rel =>
          target(main, rel)
            .flatMap(p =>
              openPart(p)
                .flatMap(in => Using.resource(in)(s => XlsbExternalHeader.read(p, s, config)))
            )
            .map(rel.id -> _)
        }
        .map(_.toMap)

    def externalTabs(c: Catalog): XLResult[Map[String, Vector[String]]] =
      val symbols = c.book.tables.linked
      val known = if symbols.nonEmpty then Right(symbols) else linkedNames(c.main, c.rels)
      known.map(_.view.mapValues(_.tabs).toMap)

    def tableCatalog(
      c: Catalog,
      spillDir: Option[Path] = None
    ): XLResult[Map[Int, XlsbFormula.Table]] =
      c.worksheets
        .flatTraverse { (tab, sheetPath) =>
          val rp = relsPath(sheetPath)
          if entry(rp).isEmpty then Right(Vector.empty)
          else
            for
              rs <- XlsbSheetRelationships.select(this, rp, XmlUtil.relTypeTable, spillDir)
              entries <- rs.relationships.toVector.traverse { rel =>
                for
                  p <- target(sheetPath, rel)
                  in <- openPart(p)
                  entry <- Using.resource(in)(
                    XlsbTableCatalog.readHeaderOf(p, tab.name.value, _, config)
                  )
                yield entry
              }
            yield entries
        }
        .flatMap(XlsbTableCatalog.index)

    def modelData(
      c: Catalog,
      cached: Option[Option[SharedStrings]] = None,
      styleCache: Option[WorkbookStyles] = None,
      dynamicCache: Option[Map[Int, ArrayMode.Dynamic]] = None,
      spillDir: Option[Path] = None
    ): XLResult[ModelData] =
      for
        st <- styleCache.fold(styles(c))(Right(_))
        strings <- cached.fold(sharedStrings(c, st))(Right(_))
        dynamic <- dynamicCache.fold(
          optionalPart(c.main, c.rels, XmlUtil.relTypeSheetMetadata)(p =>
            part(p).flatMap(XlsbDynamicMetadata.read(p, _))
          ).map(_.getOrElse(Map.empty[Int, ArrayMode.Dynamic]))
        )(Right(_))
        externals <- externalTabs(c)
        catalog <- tableCatalog(c, spillDir)
      yield ModelData(
        st,
        strings,
        dynamic,
        externals,
        catalog,
        c.book.tables.contexts(c.book.tabs, externals)
      )

    private val access = XlsbObjectReader.Access(
      part,
      owner =>
        if hasRels(owner) then relationships(relsPath(owner)) else Right(Relationships.empty),
      hasRels,
      target
    )
    private def hasRels(owner: String): Boolean = entry(relsPath(owner)).nonEmpty

    private def readModel(c: Catalog): XLResult[Workbook] =
      for
        data <- modelData(c)
        dxfs <- optionalPart(c.main, c.rels, XmlUtil.relTypeStyles)(p =>
          part(p).flatMap(XlsbDxfs.read(p, _))
        )
        sheets <- c.worksheets.traverse { (tab, p) =>
          val context = data.context(tab)
          def decode(shared: Boolean)(raw: Array[Byte], at: ARef) =
            XlsbFormula.decode(raw, at, context, shared).map {
              case XlsbFormula.Decoded.Expression(text, _) => Some(text)
              case _ => None
            }
          for
            bytes <- part(p)
            cells <- XlsbParts.worksheetModel(
              p,
              bytes,
              tab.name,
              data.strings,
              config,
              context,
              data.registry,
              (r, i) => data.rich(r, i, config.maxStringLength),
              data.dynamic
            )
            annotated <- com.tjclp.xl.ooxml.PhoneticXml.inheritSheet(
              cells,
              data.styles,
              p,
              com.tjclp.xl.ooxml.xlsb.XlsbSheetHints.read(p, bytes, sheet = true)
            )
            layout <- XlsbSheetLayout.read(p, bytes, annotated)
            sheet <- XlsbObjectReader.sheet(
              p,
              bytes,
              layout,
              access,
              data.styles.fonts,
              config.maxStringLength,
              decode(false),
              dxfs.getOrElse(Vector.empty),
              data.styles.richRunProperties
            )
            formats <- XlsbConditionalFormats.read(
              p,
              bytes,
              decode(true),
              dxfs.getOrElse(Vector.empty)
            )
            validations <- XlsbValidations.read(p, bytes, decode(true))
            sparklines <- com.tjclp.xl.ooxml.xlsb.XlsbSparklines.read(p, bytes, context)
          yield sheet.copy(
            conditionalFormats = formats.blocks,
            dataValidations = validations,
            sparklineGroups = sparklines
          )
        }
        names <- c.book.tables.definitions(c.book.tabs, data.externalTabs, data.tables)
        theme <- optionalPart(c.main, c.rels, XmlUtil.relTypeTheme)(p =>
          xmlPart(p).flatMap(x => ThemeParser.parse(x.toString).left.map(XLError.ParseError(p, _)))
        )
        core <- optionalPart("", c.root, XmlUtil.relTypeCoreProperties)(p =>
          xmlPart(p).map(DocProps.parseCoreXml)
        )
        app <- optionalPart("", c.root, XmlUtil.relTypeExtendedProperties)(p =>
          xmlPart(p).map(DocProps.parseAppXml)
        )
      yield
        val props =
          DocProps.merge(core.getOrElse(DocProps.Data.empty), app.getOrElse(DocProps.Data.empty))
        val scoped = names.flatMap(n =>
          n.localSheetId match
            case None => Some(n)
            case Some(i) => c.positions.toModel(i).map(model => n.copy(localSheetId = Some(model)))
        )
        // BIFF12 decodes whole-axis areas into the same absolute title syntax as XLSX.
        val (withTitles, remaining) =
          com.tjclp.xl.ooxml.PrintNames.extract(sheets, scoped, includeAreas = false)
        val meta = WorkbookMetadata(
          creator = props.creator,
          created = props.created,
          modified = props.modified,
          lastModifiedBy = props.lastModifiedBy,
          application = props.application,
          appVersion = props.appVersion,
          definedNames = remaining,
          theme = theme.getOrElse(ThemePalette.office),
          defaultFont = data.styles.normalFont,
          sheetStates = c.worksheets.collect {
            case (t, _) if t.visibility.nonEmpty => t.name -> t.visibility
          }.toMap,
          date1904 = c.book.date1904,
          protection = c.book.protection,
          fileSharing = c.book.fileSharing,
          calcPr = c.book.calcPr
        )
        Workbook(
          withTitles,
          meta,
          c.positions.activeToModel(c.book.activeTab).min(sheets.size - 1).max(0)
        )

    private[XlsbImport] def readWorkbook(preserve: Boolean): XLResult[Loaded] =
      for
        c <- catalog(preserve)
        workbook <-
          if preserve then readModel(c)
          else
            for
              strings <- optionalPart(c.main, c.rels, XmlUtil.relTypeSharedStrings)(p =>
                part(p).flatMap(XlsbParts.strings(p, _, config.maxStringLength))
              )
              sheets <- c.worksheets.traverse { (t, p) =>
                part(p).flatMap(
                  XlsbParts.worksheet(p, _, t.name, strings.getOrElse(Vector.empty), config)
                )
              }
            yield Workbook(
              sheets,
              WorkbookMetadata(
                date1904 = c.book.date1904,
                sheetStates = c.worksheets.collect {
                  case (t, _) if t.visibility.nonEmpty => t.name -> t.visibility
                }.toMap
              ),
              c.worksheets.indexWhere(_._1.visibility.isEmpty).max(0)
            )
      yield Loaded(
        workbook,
        c.main,
        c.worksheets.map((t, p) => t.name -> p).toMap,
        c.tabs.filter(_.kind.nonEmpty).map(_.tab.name).toSet,
        Option.when(preserve)(
          new com.tjclp.xl.ooxml.xlsb.XlsbStructuralFormulaSyntax(
            c.book,
            c.tabs.flatMap(t => t.path.map(t.tab.relId -> _)).toMap
          )
        )
      )

  def relsPath(owner: String): String =
    val slash = owner.lastIndexOf('/') + 1
    owner.take(slash) + "_rels/" + owner.drop(slash) + ".rels"
