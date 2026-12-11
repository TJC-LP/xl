package com.tjclp.xl.io

import java.io.InputStream
import java.nio.file.Path
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.util.boundary, boundary.break

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.io.streaming.{XlsbSheetAudit, ZipEntryGuard}
import com.tjclp.xl.ooxml.{ContentTypes, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.lint.{Finding, LintCategory, LintSeverity}

/**
 * Structural BIFF12 checks that can account for Excel repair messages. The worksheet and its binary
 * index are traversed together, holding at most one index block. Unknown extensions are outside
 * these checks and are skipped as complete envelopes.
 */
object XlsbPackageLint:
  def lint(path: Path, config: ReaderConfig = ReaderConfig.default): XLResult[Vector[Finding]] =
    Using(new ZipFile(path.toFile)) { z =>
      XlsbImport.forStream(z, config).flatMap(audit(_, config))
    }.toEither.left.map {
      case e: ZipEntryGuard.LimitExceeded => e.error
      case e => XLError.IOError(e.toString)
    }.flatten match
      case Left(XLError.ParseError(part, reason)) =>
        Right(Vector(Finding(part, LintCategory.BinaryStructure, "BIFF12/OPC", reason)))
      case result => result

  private def audit(pkg: XlsbImport.Package, config: ReaderConfig): XLResult[Vector[Finding]] =
    boundary:
      val findings = Vector.newBuilder[Finding]
      def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      def withPart[A](path: String)(f: InputStream => XLResult[A]) =
        Using.resource(get(pkg.openPart(path)))(in => get(f(in)))
      val catalog = get(pkg.catalog(model = false))
      val types = get(
        ContentTypes
          .fromXml(get(pkg.xmlPart("[Content_Types].xml")))
          .left
          .map(XLError.ParseError("[Content_Types].xml", _))
      )
      val names = pkg.zip.entries.asScala.filterNot(_.isDirectory).map(_.getName).toVector
      val membership = names.toSet
      for path <- names do
        if com.tjclp.xl.ooxml.OpcPartName
            .key(path) != "[content_types].xml" && types.contentType(path).isEmpty
        then
          findings += Finding(
            path,
            LintCategory.MissingContentType,
            "part",
            s"No content type for $path"
          )
        val folded = com.tjclp.xl.ooxml.OpcPartName.key(path)
        val i = folded.lastIndexOf("_rels/")
        if i >= 0 && folded.endsWith(".rels") then
          val owner = path.take(i) + path.drop(i + 6).dropRight(5)
          val rels = get(pkg.relationships(path))
          rels.relationships.filterNot(_.targetMode.contains("External")).foreach { rel =>
            val targetPart = rel.target.takeWhile(_ != '#')
            if targetPart.nonEmpty then
              val target = get(pkg.target(owner, rel.copy(target = targetPart)))
              if !membership(target) then
                findings += Finding(
                  path,
                  LintCategory.MissingPart,
                  rel.id,
                  s"Missing internal target $target"
                )
          }
      val sst = get(
        pkg.optionalPart(catalog.main, catalog.rels, XmlUtil.relTypeSharedStrings)(p =>
          Right(withPart(p)(in => XlsbSheetAudit.strings(p, in, config)))
        )
      )
      val nameEntries = get(
        com.tjclp.xl.ooxml.xlsb.Biff12.fold(
          catalog.main,
          get(pkg.part(catalog.main)),
          131,
          132,
          Vector.empty[(String, Option[String])]
        ) { (names, r) =>
          if r.kind != 39 then Right(names)
          else
            for
              raw <- r.string(9, 255)
              flags <- r.int(0)
              scope <- r.int(5)
              name = if (flags & 32) != 0 && !raw.startsWith("_xlnm.") then "_xlnm." + raw else raw
            yield names :+ (name -> Option.when(scope >= 0)(scope.toString))
        }
      )
      findings ++= com.tjclp.xl.ooxml.lint.WorkbookLint
        .definedNameValidityFindings(catalog.main, nameEntries)
      val count = sst.fold(0)(_._1)
      sst.foreach(x => findings ++= x._2)
      val styles = get(pkg.styles(catalog))
      catalog.tabs.foreach { t =>
        if t.kind.exists(_.isMacro) then
          findings += Finding(
            catalog.main,
            LintCategory.MacroSheet,
            t.tab.name.value,
            "Workbook contains a macro sheet",
            LintSeverity.Info
          )
      }
      catalog.worksheets.foreach { (_, sheetPath) =>
        val relPath = XlsbImport.relsPath(sheetPath)
        val index =
          if pkg.entry(relPath).isEmpty then None
          else
            get(pkg.relationships(relPath))
              .findByType("http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex")
              .flatMap(rel =>
                get(pkg.target(sheetPath, rel).map(p => Option.when(membership(p))(p)))
              )
        val result = Using.resource(get(pkg.openPart(sheetPath))) { in =>
          index match
            case None =>
              XlsbSheetAudit.run(sheetPath, in, None, count, styles.cellStyles.size, config)
            case Some(p) =>
              Using.resource(get(pkg.openPart(p)))(idx =>
                XlsbSheetAudit.run(
                  sheetPath,
                  in,
                  Some(p -> idx),
                  count,
                  styles.cellStyles.size,
                  config
                )
              )
        }
        result match
          case Left(XLError.ParseError(part, reason)) =>
            findings += Finding(part, LintCategory.BinaryStructure, "record", reason)
          case other => findings ++= get(other)
      }
      Right(findings.result().sortBy(f => (f.part, f.locator, f.category.toString)))
