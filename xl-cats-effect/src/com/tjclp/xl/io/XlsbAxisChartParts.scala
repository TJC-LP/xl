package com.tjclp.xl.io

import java.nio.charset.StandardCharsets
import cats.syntax.all.*
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, XmlUtil, XmlSecurity}
import com.tjclp.xl.ooxml.xlsb.{XlsbAxisCharts, XlsbFormulaGridEdit}
import com.tjclp.xl.workbooks.Workbook

private[io] object XlsbAxisChartParts:
  def apply(
    pkg: XlsbImport.Package,
    before: Workbook,
    after: Workbook,
    edits: Vector[XlsbFormulaGridEdit.Edit],
    renamed: Map[String, SheetName],
    staged: Map[String, Array[Byte]],
    removed: Set[String]
  ): XLResult[Map[String, Array[Byte]]] =
    for
      root <- pkg.xmlPart("[Content_Types].xml")
      ct <- ContentTypes.fromXml(root).left.map(XLError.ParseError("[Content_Types].xml", _))
      charts = ct.overrides.iterator
        .collect { case (path, typ) if typ == XmlUtil.ctChart => path.stripPrefix("/") }
        .filterNot(removed)
        .toVector
      result <- charts.foldM(staged) { (parts, path) =>
        for
          original <- pkg.xmlPart(path)
          current <- parts
            .get(path)
            .fold[XLResult[scala.xml.Elem]](Right(original))(bytes =>
              XmlSecurity.parseSafe(new String(bytes, StandardCharsets.UTF_8), path)
            )
          next = XlsbAxisCharts.patch(original, current, before, after, edits, renamed)
        yield
          if next == current then parts
          else parts.updated(path, next.toString.getBytes(StandardCharsets.UTF_8))
      }
    yield result
