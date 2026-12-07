package com.tjclp.xl.io

import scala.util.boundary, boundary.break
import cats.syntax.all.*
import com.tjclp.xl.context.WorksheetGridEdit
import com.tjclp.xl.ooxml.xlsb.XlsbFormulaGridEdit
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, ThreadedCommentsXml, Relationships}

/**
 * Copy the complete person and conversation payloads after validating their independent identities.
 */
private[io] object ThreadedCommentParts:
  def project(
    src: XlsbImport.Package,
    out: ConversionPackage,
    manifest: ContentTypes,
    fromBook: String,
    toBook: String,
    sheets: Vector[(String, String)],
    loss: (String, String) => Unit
  ): XLResult[Unit] = boundary:
    def take[A](v: XLResult[A]): A = v.fold(e => break(Left(e)), identity)
    def relationships(owner: String) =
      val path = XlsbImport.relsPath(owner)
      if src.entry(path).isDefined then take(src.relationships(path)) else Relationships.empty
    def one(owner: String, rel: String): Option[String] =
      relationships(owner).findAllByType(rel).toList match
        case Nil => None
        case r :: Nil if r.targetMode.forall(_ == "Internal") => Some(take(src.target(owner, r)))
        case _ =>
          break(Left(XLError.InvalidWorkbook(s"invalid threaded-comment relationship at $owner")))
    def copy(owner: String, rel: String, path: String): Unit =
      val moved = take(out.transfer(src, manifest, path))
      take(out.attach(owner, rel, moved))
      ()
    val people = one(fromBook, ThreadedCommentsXml.peopleRel).flatMap { path =>
      src.xmlPart(path).flatMap(ThreadedCommentsXml.people(path, _)) match
        case Left(e) => loss(path, e.message); None
        case Right(ids) => copy(toBook, ThreadedCommentsXml.peopleRel, path); Some(ids)
    }
    sheets.foreach { (from, to) =>
      one(from, ThreadedCommentsXml.threadRel).foreach { path =>
        val result = for
          ids <- people.toRight(XLError.ParseError(path, "missing threaded-comment person list"))
          root <- src.xmlPart(path)
          _ <- ThreadedCommentsXml.validate(path, root, ids)
        yield ()
        result match
          case Left(e) => loss(path, e.message)
          case Right(()) => copy(to, ThreadedCommentsXml.threadRel, path)
      }
    }
    Right(())

  def shift(
    pkg: XlsbImport.Package,
    catalog: XlsbImport.Catalog,
    tableParts: XlsbAxisTableParts,
    staged: Map[String, Array[Byte]],
    removed: Set[String]
  ): XLResult[Map[String, Array[Byte]]] =
    catalog.worksheets.foldM(staged) { case (byPath, (tab, sheet)) =>
      val edits = tableParts.steps
        .map(_.edit)
        .filter(_.sheet.equalsIgnoreCase(tab.name.value))
        .map(e => WorksheetGridEdit(e.axis == XlsbFormulaGridEdit.Axis.Rows, e.first, e.delta))
      val sidecar = XlsbImport.relsPath(sheet)
      if edits.isEmpty || pkg.entry(sidecar).isEmpty then Right(byPath)
      else
        for
          rels <- pkg.relationships(sidecar)
          paths <- rels
            .findAllByType(ThreadedCommentsXml.threadRel)
            .toVector
            .traverse(pkg.target(sheet, _))
          mapped <- paths.filterNot(removed).foldM(byPath) { (current, part) =>
            val source = current.get(part).fold(pkg.xmlPart(part))(b => pkg.xmlBytes(part, b))
            source.flatMap(root =>
              ThreadedCommentsXml.move(part, root, WorksheetGridEdit.anchor(edits, _)).map {
                updated =>
                  if updated eq root then current
                  else current.updated(part, ConversionPackage.xmlBytes(updated))
              }
            )
          }
        yield mapped
    }
