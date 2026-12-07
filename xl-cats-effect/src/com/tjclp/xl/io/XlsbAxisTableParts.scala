package com.tjclp.xl.io

import java.util.Arrays
import cats.syntax.all.*
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.xlsb.{XlsbAxisTableFormulas, XlsbFormula, XlsbSingleCellMappings}

private[io] final case class XlsbAxisTableParts(
  steps: Vector[XlsbAxisTableFormulas.Step],
  contexts: Map[String, XlsbFormula.Context],
  external: Set[Int]
):
  def apply(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    staged: Map[String, Array[Byte]],
    removed: Set[String]
  ): XLResult[Map[String, Array[Byte]]] =
    c.worksheets.foldM(staged) { case (parts, (tab, sheet)) =>
      val rp = XlsbImport.relsPath(sheet)
      if pkg.entry(rp).isEmpty then Right(parts)
      else
        for
          rels <- pkg.relationships(rp)
          paths <- rels.relationships.toVector
            .filter(r =>
              r.targetMode.forall(
                _ == "Internal"
              ) && (r.`type` == XmlUtil.relTypeTable || r.`type` == XmlUtil.relTypeTable + "SingleCells")
            )
            .traverse(r =>
              pkg
                .target(sheet, r)
                .map(path => path -> (r.`type` == XmlUtil.relTypeTable + "SingleCells"))
            )
          next <- paths.filterNot(p => removed(p._1)).foldM(parts) {
            case (written, (path, single)) =>
              for
                original <- pkg.part(path)
                current = written.getOrElse(path, original)
                out <-
                  if single then
                    XlsbSingleCellMappings.move(path, current, tab.name.value, steps.map(_.edit))
                  else
                    XlsbAxisTableFormulas(
                      path,
                      original,
                      current,
                      tab.name.value,
                      steps,
                      contexts(sheet),
                      external
                    )
              yield if Arrays.equals(out, current) then written else written.updated(path, out)
          }
        yield next
    }
