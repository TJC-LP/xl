package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import java.net.URI
import java.nio.file.Path
import java.util.zip.{ZipException, ZipFile}

import scala.jdk.CollectionConverters.*
import scala.util.{Try, Using}

import cats.syntax.all.*

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.context.{SourceContext, SourceContent, XlsbSource}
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
import com.tjclp.xl.ooxml.xlsb.XlsbParts
import com.tjclp.xl.workbooks.{Workbook, WorkbookMetadata}

/** ZIP I/O boundary for the experimental, in-memory BIFF12 values importer. */
private[io] object XlsbImport:
  def read(path: Path, config: ReaderConfig): XLResult[Workbook] =
    withPackage(path, config)(_.readWorkbook(preserve = false).map(_.workbook))

  private final case class Loaded(
    workbook: Workbook,
    workbookPart: String,
    sheetPaths: Map[SheetName, String],
    preservedTabs: Set[SheetName]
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
          loaded.workbook.copy(sourceContext =
            Some(
              ctx.copy(
                preservedSheetNames = loaded.preservedTabs,
                content = SourceContent
                  .Xlsb(
                    ctx.content.physical,
                    XlsbSource(
                      loaded.workbookPart,
                      loaded.workbook,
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

  private def validateArchive(zip: ZipFile, config: ReaderConfig): XLResult[Unit] =
    if config.maxEntryCount > 0 && zip.size() > config.maxEntryCount then
      Left(XLError.SecurityError(s"XLSB archive exceeds entry limit ${config.maxEntryCount}"))
    else
      val entries = zip.entries().asScala.toVector
      if entries.distinctBy(_.getName).size != entries.size then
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

  private[io] final class Package(val zip: ZipFile, config: ReaderConfig):
    def manifest = zip
      .entries()
      .asScala
      .foldLeft(PartManifestBuilder.empty) { (builder, e) =>
        builder.recordZipMetadata(e.getName, e.getSize, e.getCompressedSize, e.getCrc, e.getMethod)
      }
      .build()

    def part(path: String): XLResult[Array[Byte]] =
      Option(zip.getEntry(path)).toRight(XLError.ParseError(path, "missing XLSB part")).flatMap {
        entry =>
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

    def relationships(path: String): XLResult[Relationships] =
      for
        bytes <- part(path)
        xml <- Try {
          val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
          scala.xml.XML.withSAXParser(parser).load(new ByteArrayInputStream(bytes))
        }.toEither.left.map(e => XLError.ParseError(path, e.toString))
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
      yield raw.drop(1)
      path.toRight(
        XLError.ParseError(owner, s"invalid internal relationship target '${rel.target}'")
      )

    private[XlsbImport] def readWorkbook(preserve: Boolean): XLResult[Loaded] =
      for
        root <- relationships("_rels/.rels")
        main <- root
          .findByType(XmlUtil.relTypeOfficeDocument)
          .toRight(XLError.InvalidWorkbook("missing workbook relationship"))
        path <- target("", main)
        bytes <- part(path)
        book <- XlsbParts.workbook(path, bytes)
        slash = path.lastIndexOf('/') + 1
        rels <- relationships(path.take(slash) + "_rels/" + path.drop(slash) + ".rels")
        strings <- rels.findByType(XmlUtil.relTypeSharedStrings).traverse { rel =>
          target(path, rel)
            .flatMap(p => part(p).flatMap(XlsbParts.strings(p, _, config.maxStringLength)))
        }
        byId = rels.relationships.iterator.map(r => r.id -> r).toMap
        tabs <- book.tabs.traverse { tab =>
          for
            rel <- byId
              .get(tab.relId)
              .toRight(XLError.ParseError(path, s"missing sheet relationship ${tab.relId}"))
            _ <- Either.cond(
              rel.`type` == XmlUtil.relTypeWorksheet || (preserve && SheetKinds.nonWorksheetRelTypes
                .contains(rel.`type`)),
              (),
              XLError.InvalidWorkbook(s"unsupported XLSB sheet '${tab.name.value}' (${rel.`type`})")
            )
            sheetPath <- target(path, rel)
          yield (tab, sheetPath, rel.`type` == XmlUtil.relTypeWorksheet)
        }
        _ <- Either.cond(
          tabs.distinctBy(_._2).size == tabs.size,
          (),
          XLError.InvalidWorkbook("duplicate XLSB worksheet target")
        )
        worksheets = tabs.collect { case (tab, sheetPath, true) => tab -> sheetPath }
        sheets <- worksheets.traverse { (tab, sheetPath) =>
          part(sheetPath).flatMap(
            XlsbParts.worksheet(sheetPath, _, tab.name, strings.getOrElse(Vector.empty), config)
          )
        }
      yield
        val states = worksheets.collect {
          case (t, _) if t.visibility.nonEmpty => t.name -> t.visibility
        }.toMap
        val active = worksheets.indexWhere(_._1.visibility.isEmpty).max(0)
        val workbook =
          Workbook(sheets, WorkbookMetadata(sheetStates = states, date1904 = book.date1904), active)
        Loaded(
          workbook,
          path,
          worksheets.map((t, p) => t.name -> p).toMap,
          tabs.collect { case (t, _, false) => t.name }.toSet
        )
