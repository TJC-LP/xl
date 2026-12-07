package com.tjclp.xl.io

import java.nio.file.Path
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{OoxmlComments, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbSheetObjects}

private[io] object ConversionNotes:
  /**
   * Read the staged physical note bodies. The public editable model can omit a displayed author
   * heading and does not distinguish all original font runs from the synthesized author run.
   */
  def read(
    source: XlsbImport.Package,
    catalog: Option[XlsbImport.Catalog],
    parts: Vector[(Int, String)],
    loss: (String, String) => Unit
  ): XLResult[Map[Int, OoxmlComments]] =
    for
      styles <- catalog.filter(_ => parts.nonEmpty).traverse(source.styles)
      notes <- parts.traverse { (index, path) =>
        val parsed = styles match
          case Some(st) =>
            for
              bytes <- source.part(path)
              _ <- Biff12.foldWithContext(path, bytes, ()) { (_, record, block) =>
                if !(block.isEmpty && record.kind >= 628 && record.kind <= 637) &&
                  !(Biff12.excelBlock(block, 37) && record.kind == 3072)
                then loss(path, s"unconverted binary comment record ${record.kind}")
                Right(())
              }
              raw <- XlsbSheetObjects.rawComments(
                path,
                bytes,
                st.fonts,
                source.stringLimit,
                st.richRunProperties
              )
            yield raw
          case None =>
            for
              root <- source.xmlPart(path)
              raw <- OoxmlComments.fromXml(root).left.map(XLError.ParseError(path, _))
            yield
              raw.otherChildren.foreach(e => loss(path, s"unconverted comments element ${e.label}"))
              raw.comments.foreach { n =>
                n.otherAttrs.keys.foreach(k => loss(path, s"${n.ref.toA1} comment attribute $k"))
                n.otherChildren.foreach(e =>
                  loss(path, s"${n.ref.toA1} comment element ${e.label}")
                )
                if n.shapeId != 0 then loss(path, s"${n.ref.toA1} XML comment shapeId")
              }
              raw.copy(authors = (root \ "authors" \ "author").map(_.text).toVector)
        parsed.map(index -> _)
      }
    yield notes.toMap

  def writeXml(
    out: ConversionPackage,
    notes: Map[Int, OoxmlComments],
    sourceFontIds: Option[Map[Int, Int]] = None
  ): XLResult[Unit] =
    notes.toVector.sortBy(_._1).traverse_ { (i, original) =>
      val raw = sourceFontIds.fold(original)(m =>
        original.copy(comments = original.comments.map { n =>
          val t = n.text
          n.copy(text =
            t.copy(phonetics =
              t.phonetics.map(_.mapStyles(s => s.copy(fontId = m.getOrElse(s.fontId, s.fontId))))
            )
          )
        })
      )
      val owner = s"xl/worksheets/sheet${i + 1}.xml"
      for
        rels <- out.relations(owner)
        _ <- rels.findByType(XmlUtil.relTypeComments) match
          case Some(rel) =>
            val target = Path
              .of(ConversionPackage.parent(owner))
              .resolve(rel.target)
              .normalize()
              .toString
              .replace('\\', '/')
              .stripPrefix("/")
            out.editXml(target)(_ => raw.toXml)
          case None if raw.comments.isEmpty =>
            // A comments part with an author directory but no notes has no cell in the model.
            // It still owns an OPC relationship, and a VML drawing is unnecessary.
            val target =
              Iterator.from(1).map(n => s"xl/comments$n.xml").dropWhile(out.hasPart).next()
            out.add(target, ConversionPackage.xmlBytes(raw.toXml), XmlUtil.ctComments)
            out.attach(owner, XmlUtil.relTypeComments, target).map(_ => ())
          case None => Left(XLError.InvalidWorkbook(s"missing comments relationship on $owner"))
      yield ()
    }
