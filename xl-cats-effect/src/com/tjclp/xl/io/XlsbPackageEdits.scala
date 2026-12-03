package com.tjclp.xl.io

import java.nio.file.{Files, FileSystems, Path}
import java.nio.file.attribute.BasicFileAttributeView
import scala.util.Using

import cats.syntax.all.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.Cell
import com.tjclp.xl.context.{SourceContext, XlsbSource}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.XlsbRecordEdits
import com.tjclp.xl.sheets.Sheet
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

  private def changes(before: Sheet, after: Sheet): XLResult[Map[ARef, Cell]] =
    if before.copy(cells = after.cells) != after then
      Left(unsupported(s"sheet properties on ${after.name.value}"))
    else if before.cells.size != after.cells.size then
      Left(unsupported("inserting or deleting cells"))
    else
      after.cells.iterator.foldLeft[XLResult[Map[ARef, Cell]]](Right(Map.empty)) { (acc, cell) =>
        acc.flatMap { edits =>
          before.cells.get(cell.ref) match
            case None => Left(unsupported("moving cells"))
            case Some(old) if old == cell => Right(edits)
            case Some(old) if old.copy(value = cell.value) == cell =>
              Right(edits.updated(cell.ref, cell))
            case _ => Left(unsupported(s"cell style or hyperlink at ${cell.toA1}"))
        }
      }

  private def relsPath(owner: String): String =
    val slash = owner.lastIndexOf('/') + 1
    owner.take(slash) + "_rels/" + owner.drop(slash) + ".rels"

  private def sheetParts(
    pkg: XlsbImport.Package,
    path: String,
    before: Sheet,
    after: Sheet,
    date1904: Boolean
  ): XLResult[(Map[String, Array[Byte]], Int)] =
    for
      edits <- changes(before, after)
      original <- pkg.part(path)
      sheet <- XlsbRecordEdits.cells(path, original, edits, date1904)
      rels = relsPath(path)
      indexes <-
        if Option(pkg.zip.getEntry(rels)).isEmpty then Right(Seq.empty)
        else
          pkg
            .relationships(rels)
            .flatMap(_.findAllByType(indexRel).toList.traverse { rel =>
              for
                indexPath <- pkg.target(path, rel)
                source <- pkg.part(indexPath)
                updated <- sheet.relocateIndex(indexPath, source)
              yield indexPath -> updated
            })
    yield (indexes.toMap.updated(path, sheet.bytes), sheet.removedSharedRefs)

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
          dirty = original.sheets.zip(workbook.sheets).filter((a, b) => a != b)
          patched <- dirty.traverse { (before, after) =>
            ctx.sheetPathMapping
              .get(before.name)
              .toRight(XLError.InvalidWorkbook("lost XLSB worksheet identity"))
              .flatMap(sheetParts(pkg, _, before, after, workbook.metadata.date1904))
          }
          book <- pkg.part(binary.workbookPart)
          recalc <- XlsbRecordEdits.recalculate(binary.workbookPart, book)
          removed = patched.map(_._2).sum
          sst <-
            if removed == 0 then Right(Map.empty[String, Array[Byte]])
            else
              for
                rels <- pkg.relationships(relsPath(binary.workbookPart))
                rel <- rels
                  .findByType(XmlUtil.relTypeSharedStrings)
                  .toRight(XLError.InvalidWorkbook("missing source shared strings"))
                path <- pkg.target(binary.workbookPart, rel)
                source <- pkg.part(path)
                updated <- XlsbRecordEdits.decrementSst(path, source, removed)
              yield Map(path -> updated)
        yield patched.iterator.flatMap(_._1).toMap ++ sst + (binary.workbookPart -> recalc)
      }
      planned.map { replacements =>
        Using.resource(FileSystems.newFileSystem(temp)) { fs =>
          replacements.toVector.sortBy(_._1).foreach { (name, bytes) =>
            val path = fs.getPath("/" + name)
            val view = Files.getFileAttributeView(path, classOf[BasicFileAttributeView])
            val previous = view.readAttributes()
            Files.write(path, bytes)
            view.setTimes(previous.lastModifiedTime, previous.lastAccessTime, previous.creationTime)
          }
        }
      }
