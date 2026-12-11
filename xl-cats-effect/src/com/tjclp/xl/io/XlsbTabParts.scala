package com.tjclp.xl.io

import java.nio.charset.StandardCharsets
import com.tjclp.xl.ooxml.OpcPartName
import scala.collection.mutable
import scala.xml.{Elem, Node}
import scala.util.boundary, boundary.break

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.charts.DataRef
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, Relationship, Relationships, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.XlsbDirectory

/**
 * Reconcile the package graph when worksheet identities change. Drop only parts whose last incoming
 * path from the package root disappears. Shared drawings, media and unrelated orphans keep their
 * original bytes.
 */
private[io] object XlsbTabParts:
  final case class Change(parts: Map[String, Array[Byte]], removed: Set[String])

  /**
   * Chart parts are DrawingML in both dialects. Overlay only sheet qualifiers on series formulas,
   * keeping unmodeled shapes, chart styles, cached series and all other XML nodes.
   */
  def charts(
    pkg: XlsbImport.Package,
    renamed: Map[String, SheetName],
    deleted: Set[String]
  ): XLResult[Map[String, Array[Byte]]] = boundary:
    if renamed.isEmpty && deleted.isEmpty then Right(Map.empty)
    else
      def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      val ct = get(
        ContentTypes
          .fromXml(get(pkg.xmlPart("[Content_Types].xml")))
          .left
          .map(XLError.ParseError("[Content_Types].xml", _))
      )
      val changed = ct.overrides.iterator
        .collect { case (p, t) if t == XmlUtil.ctChart => p.stripPrefix("/") }
        .flatMap { p =>
          val root = get(pkg.xmlPart(p))
          def patch(n: Node): Node = n match
            case e: Elem if e.label == "f" && e.namespace == XmlUtil.nsChart =>
              DataRef.parse(e.text) match
                case Some(ref) if deleted(ref.sheet.folded) =>
                  e.copy(child = Seq(scala.xml.Text("#REF!")))
                case Some(ref) =>
                  renamed
                    .get(ref.sheet.folded)
                    .fold(e)(name =>
                      e.copy(child =
                        Seq(
                          scala.xml.Text(
                            SheetName.quoteForFormula(name.value) + e.text
                              .substring(e.text.lastIndexOf('!'))
                          )
                        )
                      )
                    )
                case None => e
            case e: Elem =>
              val kids = e.child.map(patch)
              if kids == e.child then e else e.copy(child = kids)
            case other => other
          val output = patch(root)
          Option.when(output != root)(p -> output.toString.getBytes(StandardCharsets.UTF_8))
        }
        .toMap
      Right(changed)

  def apply(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    plan: XlsbDirectory.Plan,
    removeCalcChain: Boolean,
    newStylePath: Option[String] = None
  ): XLResult[Change] = boundary:
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val added = plan.worksheets.filter(_.source.isEmpty)
    val deletedIds = plan.deleted.map(_.ref.relationshipId).toSet
    val removeIds = deletedIds ++ Option
      .when(removeCalcChain)(c.rels.findAllByType(XmlUtil.relTypeCalcChain).map(_.id))
      .toList
      .flatten
    if added.isEmpty && removeIds.isEmpty && newStylePath.isEmpty then
      Right(Change(Map.empty, Set.empty))
    else
      val sheetRels =
        added.map(s =>
          Relationship(
            s.ref.relationshipId,
            XmlUtil.relTypeWorksheet,
            OpcPartName.relative(c.main, s.path)
          )
        )
      val newRelations = sheetRels ++ newStylePath.toList.map { path =>
        val ids = (c.rels.relationships ++ sheetRels).map(_.id).toSet
        val id = Iterator.from(1).map(n => s"xlStyle$n").find(n => !ids(n)).getOrElse("xlStyles")
        Relationship(id, XmlUtil.relTypeStyles, OpcPartName.relative(c.main, path))
      }
      val original = c.rels.relationships
      val dropped = original.filter(r => removeIds(r.id))
      val remaining = original.filterNot(r => removeIds(r.id)) ++ newRelations
      def targets(owner: String, rels: Seq[Relationship]) =
        rels.iterator
          .filterNot(_.targetMode.contains("External"))
          .map(r => get(pkg.target(owner, r)))
          .toVector
      def closure(start: Seq[String], patchedMain: Boolean): Set[String] =
        val seen = mutable.Set.empty[String]
        val pending = mutable.ArrayDeque.from(start)
        while pending.nonEmpty do
          val owner = pending.removeHead()
          if seen.add(owner) then
            val rp = XlsbImport.relsPath(owner)
            if pkg.entry(rp).isDefined then
              seen += rp
              val rel =
                if patchedMain && owner == c.main then remaining
                else get(pkg.relationships(rp)).relationships
              pending ++= targets(owner, rel)
        seen.toSet
      val candidates = closure(targets(c.main, dropped), false)
      val kept =
        if candidates.isEmpty then Set.empty[String]
        else closure(targets("", c.root.relationships), true)
      val remove = candidates -- kept
      val relPath = XlsbImport.relsPath(c.main)
      val oldRels = get(pkg.xmlPart(relPath))
      val oldTypes = get(pkg.xmlPart("[Content_Types].xml"))
      def value(e: Node, attr: String) = (e \ s"@$attr").text
      def xml(e: Elem) = e.toString.getBytes(StandardCharsets.UTF_8)
      val relNodes = newRelations.map(r =>
        XmlUtil.elem("Relationship", "Id" -> r.id, "Type" -> r.`type`, "Target" -> r.target)()
      )
      val sheetTypes = added.map(s =>
        XmlUtil.elem(
          "Override",
          "PartName" -> ("/" + s.path),
          "ContentType" -> "application/vnd.ms-excel.worksheet"
        )()
      )
      val contentNodes = sheetTypes ++ newStylePath.toList.map { p =>
        XmlUtil.elem(
          "Override",
          "PartName" -> ("/" + p),
          "ContentType" -> "application/vnd.ms-excel.styles"
        )()
      }
      val rels = oldRels.copy(child =
        oldRels.child.filterNot(n =>
          n.label == "Relationship" && removeIds(value(n, "Id"))
        ) ++ relNodes
      )
      val types = oldTypes.copy(child =
        oldTypes.child.filterNot(n =>
          n.label == "Override" && remove(value(n, "PartName").stripPrefix("/"))
        ) ++ contentNodes
      )
      Right(Change(Map(relPath -> xml(rels), "[Content_Types].xml" -> xml(types)), remove))
