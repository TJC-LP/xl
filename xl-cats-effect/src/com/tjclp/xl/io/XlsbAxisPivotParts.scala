package com.tjclp.xl.io

import java.util.Arrays
import cats.syntax.all.*
import com.tjclp.xl.addressing.{CellRange, RefType}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{Relationship, Relationships}
import com.tjclp.xl.ooxml.xlsb.{XlsbAxisPivots, XlsbFormula, XlsbFormulaGridEdit}
import com.tjclp.xl.workbooks.Workbook

/**
 * Resolve cache definitions and reports through their relationships. Work on the bytes already
 * staged by table edits so an edit to a named source and the refresh policy compose.
 */
private[io] final case class XlsbAxisPivotParts(
  source: Workbook,
  edits: Vector[XlsbFormulaGridEdit.Edit],
  tables: Map[Int, XlsbFormula.Table]
):
  private def named(scope: Option[String], name: String): Option[(String, CellRange)] =
    tables.valuesIterator
      .find(t =>
        (t.name.equalsIgnoreCase(name) || t.displayName.equalsIgnoreCase(name)) && scope.forall(
          _.equalsIgnoreCase(t.sheet)
        )
      )
      .map(t => t.sheet -> t.range)
      .orElse {
        val matching = source.metadata.definedNames.filter(_.name.equalsIgnoreCase(name))
        val n = scope
          .flatMap(s =>
            matching.find(
              _.localSheetId.flatMap(source.sheets.lift).exists(_.name.value.equalsIgnoreCase(s))
            )
          )
          .orElse(matching.find(_.localSheetId.isEmpty))
        n.flatMap(d =>
          RefType.parse(d.formula.stripPrefix("=")).toOption.flatMap {
            case RefType.QualifiedRange(sheet, r) => Some(sheet.value -> r)
            case RefType.QualifiedCell(sheet, a) => Some(sheet.value -> CellRange(a, a))
            case RefType.Range(r) => scope.map(_ -> r)
            case RefType.Cell(a) => scope.map(_ -> CellRange(a, a))
          }
        )
      }
  def apply(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    staged: Map[String, Array[Byte]]
  ): XLResult[Map[String, Array[Byte]]] =
    def targets(owner: String, rels: Relationships, kind: String) =
      rels.relationships.toVector
        .filter(r => r.`type`.endsWith("/" + kind) && r.targetMode.forall(_ == "Internal"))
        .traverse(pkg.target(owner, _))
    def patch(path: String)(f: Array[Byte] => XLResult[Array[Byte]]) =
      staged
        .get(path)
        .fold(pkg.part(path))(Right(_))
        .flatMap(b => f(b).map(n => Option.when(!Arrays.equals(b, n))(path -> n)))
    for
      caches <- targets(c.main, c.rels, "pivotCacheDefinition")
      cacheChanges <- caches.distinct.traverse(path =>
        patch(path)(XlsbAxisPivots.cache(path, _, edits, named))
      )
      locations <- c.worksheets.flatTraverse { (tab, p) =>
        val local = edits.filter(_.sheet.equalsIgnoreCase(tab.name.value))
        val links = XlsbImport.relsPath(p)
        if local.isEmpty || Option(pkg.zip.getEntry(links)).isEmpty then Right(Vector.empty)
        else
          pkg
            .relationships(links)
            .flatMap(targets(p, _, "pivotTable"))
            .flatMap(_.traverse(path => patch(path)(XlsbAxisPivots.report(path, _, local))))
      }
    yield staged ++ cacheChanges.flatten ++ locations.flatten
