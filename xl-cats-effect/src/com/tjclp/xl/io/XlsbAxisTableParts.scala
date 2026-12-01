package com.tjclp.xl.io

import java.util.Arrays
import cats.syntax.all.*
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.xlsb.{XlsbAxisTableFormulas, XlsbFormula}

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
      if Option(pkg.zip.getEntry(rp)).isEmpty then Right(parts)
      else
        for
          rels <- pkg.relationships(rp)
          paths <- rels.relationships.toVector
            .filter(r =>
              r.targetMode.forall(
                _ == "Internal"
              ) && (r.`type` == XmlUtil.relTypeTable || r.`type` == XmlUtil.relTypeTable + "SingleCells")
            )
            .traverse(pkg.target(sheet, _))
          next <- paths.filterNot(removed).foldM(parts) { (written, path) =>
            for
              original <- pkg.part(path)
              current = written.getOrElse(path, original)
              out <- XlsbAxisTableFormulas(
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
