package com.tjclp.xl.cli.query

import java.nio.file.{Files, Path}

import scala.jdk.CollectionConverters.*

import cats.effect.IO
import cats.syntax.all.*

import com.tjclp.xl.io.ExcelIO

/** A workbook the locator picked, how well it matched the entity words, and which words. */
final case class WorkbookCandidate(path: Path, score: Double, matched: Vector[String])
    derives CanEqual

/**
 * Step 1 of a query: which workbooks to search. The folder scan below is a stand-in; a document
 * index (Loom) implements the same trait and hands its picks to [[CellQuery.search]].
 */
trait WorkbookLocator:

  /** Words that name workbooks (file-name tokens): what makes a query word an entity. */
  def vocabulary: Set[String]

  def locate(query: ParsedQuery): IO[Vector[WorkbookCandidate]]

/** One workbook of the folder catalogue: its file-name tokens and sheet names (no cells read). */
final case class CatalogEntry(path: Path, fileTokens: Vector[String], sheetNames: Vector[String])
    derives CanEqual

/**
 * The stand-in for Loom: every `.xlsx`, `.xlsm` and `.xlsb` under the roots (depth 3, lock files
 * and dot files skipped, sorted by path). With entity words a workbook scores the share of them its
 * file name (1.0 each) or sheet names (0.8 each) contain, and only the best non-zero score is kept;
 * without, every workbook is a candidate, those whose names hold more of the terms first, capped at
 * `maxWorkbooks`.
 */
final class FolderLocator(val catalog: Vector[CatalogEntry], maxWorkbooks: Int)
    extends WorkbookLocator:

  val vocabulary: Set[String] = catalog.flatMap(_.fileTokens).toSet

  def locate(query: ParsedQuery): IO[Vector[WorkbookCandidate]] = IO.pure(pick(query))

  /** [[locate]], pure. */
  def pick(query: ParsedQuery): Vector[WorkbookCandidate] =
    if query.entity.isEmpty then
      catalog
        .map { e =>
          val names = e.fileTokens.flatMap(Labels.tokens) ++ e.sheetNames.flatMap(Labels.tokens)
          e -> query.terms.filter(names.contains)
        }
        .sortBy((e, hits) => (-hits.size, e.path.toString))
        .take(maxWorkbooks)
        .map((e, hits) => WorkbookCandidate(e.path, 1.0, hits))
    else
      val scored = catalog.map { e =>
        val sheetWords = e.sheetNames.flatMap(QueryText.fileTokens).toSet
        val parts = query.entity.map { w =>
          if e.fileTokens.contains(w) then w -> 1.0
          else if sheetWords.contains(w) then w -> 0.8
          else w -> 0.0
        }
        val score = parts.map(_._2).sum / query.entity.size
        WorkbookCandidate(e.path, score, parts.collect { case (w, s) if s > 0.0 => w })
      }
      val best = scored.map(_.score).maxOption.getOrElse(0.0)
      if best <= 0.0 then Vector.empty
      else scored.filter(_.score == best).take(maxWorkbooks)

object FolderLocator:

  val extensions: Vector[String] = Vector(".xlsx", ".xlsm", ".xlsb")

  /** Whether a file name is a workbook the catalogue lists. */
  def listed(name: String): Boolean =
    val lower = name.toLowerCase
    !name.startsWith("~$") && !name.startsWith(".") && extensions.exists(lower.endsWith)

  /** The workbook files under `roots`, depth 3, sorted by path. */
  def files(roots: Vector[Path]): IO[Vector[Path]] =
    roots
      .traverse { root =>
        IO.blocking {
          val stream = Files.walk(root, 3)
          try
            stream.iterator.asScala
              .filter(p => Files.isRegularFile(p) && listed(p.getFileName.toString))
              .toVector
          finally stream.close()
        }
      }
      .map(_.flatten.distinct.sortBy(_.toString))

  /**
   * Build the catalogue: file-name tokens plus sheet names from the workbook metadata. A file whose
   * metadata cannot be read is listed by name alone and reported through `warn`.
   */
  def load(
    roots: Vector[Path],
    excel: ExcelIO[IO],
    maxWorkbooks: Int,
    warn: String => IO[Unit]
  ): IO[FolderLocator] =
    files(roots).flatMap { paths =>
      paths
        .traverse { p =>
          excel
            .readMetadata(p)
            .map(_.sheets.map(_.name.value))
            .handleErrorWith(e =>
              warn(
                s"${p.getFileName}: cannot read sheet names (${Option(e.getMessage).getOrElse(e.toString)})"
              )
                .as(Vector.empty)
            )
            .map(sheets => CatalogEntry(p, QueryText.fileTokens(p.getFileName.toString), sheets))
        }
        .map(new FolderLocator(_, maxWorkbooks))
    }
