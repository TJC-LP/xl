package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, Node, Null, Text, UnprefixedAttribute}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row, SheetName}
import com.tjclp.xl.charts.DataRef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.chart.ChartCaches
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

/**
 * Update chart reference formulas and their existing caches, including series in source DrawingML
 * that the chart model does not project. Preserve styling, literal data and unrelated charts. A
 * full-axis series visits stored cells only.
 */
private[xl] object XlsbAxisCharts:
  private type Location = Vector[(String, String, Int)]
  private def chart(e: Elem, name: String): Boolean =
    e.namespace == XmlUtil.nsChart && e.label == name
  private def child(e: Elem, tag: String) = e.child.collectFirst {
    case n: Elem if chart(n, tag) => n
  }
  private def ref(e: Elem) =
    e.namespace == XmlUtil.nsChart && Set("numRef", "strRef", "multiLvlStrRef")(e.label)
  private def node(e: Elem, name: String, children: Seq[Node] = Nil) =
    Elem(e.prefix, name, Null, e.scope, minimizeEmpty = children.isEmpty, children*)
  private def attr(e: Elem, key: String, value: String): Elem =
    e % new UnprefixedAttribute(key, value, e.attributes.remove(key))

  private def move(d: DataRef, edits: Vector[XlsbFormulaGridEdit.Edit]): Option[DataRef] =
    edits.foldLeft(Option(d)) { (previous, e) =>
      previous.flatMap { p =>
        val r = p.range
        if !p.sheet.value.equalsIgnoreCase(e.sheet) then Some(p)
        else
          e.axis match
            case XlsbFormulaGridEdit.Axis.Rows =>
              GridAxisShift
                .interval(r.rowStart.index0, r.rowEnd.index0, e.first, e.delta, Row.MaxIndex0)
                .map((a, b) =>
                  p.copy(range =
                    CellRange(ARef.from0(r.colStart.index0, a), ARef.from0(r.colEnd.index0, b))
                  )
                )
            case XlsbFormulaGridEdit.Axis.Columns =>
              GridAxisShift
                .interval(r.colStart.index0, r.colEnd.index0, e.first, e.delta, Column.MaxIndex0)
                .map((a, b) =>
                  p.copy(range =
                    CellRange(ARef.from0(a, r.rowStart.index0), ARef.from0(b, r.rowEnd.index0))
                  )
                )
      }
    }

  private def points(
    s: Sheet,
    r: CellRange,
    numeric: Boolean,
    date1904: Boolean
  ): Vector[(Int, String)] =
    s.cells
      .inRange(r)
      .flatMap { c =>
        val v = c.value match
          case CellValue.Formula(_, Some(result), _) => result
          case x => x
        val text = v match
          case CellValue.DateTime(dt) if date1904 =>
            Some(XmlUtil.plainNumber(CellValue.dateTimeToExcelSerial(dt, date1904 = true)))
          case _ => if numeric then ChartCaches.numText(v) else ChartCaches.strText(v)
        text.map(t =>
          (c.ref.row.index0 - r.rowStart.index0) * r.width + (c.ref.col.index0 - r.colStart.index0) -> t
        )
      }
      .toVector

  private def cache(e: Elem, count: Int, values: Vector[(Int, String)]): Elem =
    val old = e.child
      .collect { case p: Elem if chart(p, "pt") => p }
      .flatMap(p => p.attribute("idx").flatMap(_.text.toIntOption).map(_ -> p))
      .toMap
    val pts = values.map { (i, text) =>
      old.get(i) match
        case Some(point) =>
          child(point, "v") match
            case Some(value) if value.text == text => point
            case Some(value) =>
              point.copy(child =
                point.child.map(n => if n eq value then value.copy(child = Seq(Text(text))) else n)
              )
            case None => point.copy(child = node(point, "v", Seq(Text(text))) +: point.child)
        case None => attr(node(e, "pt", Seq(node(e, "v", Seq(Text(text))))), "idx", i.toString)
    }
    val found = child(e, "ptCount")
    val size = attr(found.getOrElse(node(e, "ptCount")), "val", count.toString)
    val rest = e.child.filterNot {
      case n: Elem => chart(n, "pt") || chart(n, "ptCount")
      case _ => false
    }
    val insert = rest.indexWhere { case n: Elem => chart(n, "extLst"); case _ => false }
    val (head, tail) = rest.splitAt(if insert < 0 then rest.size else insert)
    e.copy(child = head ++ Seq(size) ++ pts ++ tail)

  def patch(
    original: Elem,
    staged: Elem,
    before: Workbook,
    after: Workbook,
    edits: Vector[XlsbFormulaGridEdit.Edit],
    renamed: Map[String, SheetName]
  ): Elem =
    def walk(root: Elem)(f: (Elem, Location) => Elem): Elem =
      def loop(e: Elem, path: Location): Elem =
        if ref(e) then f(e, path)
        else
          val seen = scala.collection.mutable.Map.empty[(String, String), Int]
          val kids = e.child.map {
            case x: Elem =>
              val key = Option(x.namespace).getOrElse("") -> x.label
              val i = seen.getOrElse(key, 0); seen.update(key, i + 1)
              loop(x, path :+ ((key._1, key._2, i)))
            case n => n
          }
          if kids == e.child then e else e.copy(child = kids)
      loop(root, Vector.empty)
    val saved = Map.newBuilder[Location, (String, DataRef)]
    walk(original) { (e, path) =>
      child(e, "f").foreach(f => DataRef.parse(f.text).foreach(d => saved += path -> (f.text, d)))
      e
    }
    val old = saved.result()
    val originals = before.sheets.map(s => s.name.folded -> s).toMap
    val updated = after.sheets.map(s => s.name.folded -> s).toMap
    walk(staged) { (e, path) =>
      (old.get(path), child(e, "f")) match
        case (Some((text, prior)), Some(f)) =>
          val destination =
            move(prior, edits).map(p => p.copy(sheet = renamed.getOrElse(p.sheet.folded, p.sheet)))
          val authored = DataRef.parse(f.text)
          val matchSource = f.text == text || authored.exists(a =>
            a.range == prior.range && renamed.get(prior.sheet.folded).contains(a.sheet)
          )
          val next = if matchSource then destination else authored
          val cacheName = e.label.stripSuffix("Ref") + "Cache"
          val existing = child(e, cacheName)
          val rewritten =
            if matchSource && next != Some(prior) then next.fold("#REF!")(_.toFormula) else f.text
          val numeric = e.label == "numRef"
          val replacement = (next, existing) match
            case (None, _) if matchSource => None
            case (Some(d), Some(n))
                if d.isVector && prior.isVector && e.label != "multiLvlStrRef" =>
              (originals.get(prior.sheet.folded), updated.get(d.sheet.folded)) match
                case (Some(a), Some(b)) =>
                  val values = points(b, d.range, numeric, after.metadata.date1904)
                  if d.cellCount != prior.cellCount || values != points(
                      a,
                      prior.range,
                      numeric,
                      before.metadata.date1904
                    )
                  then Some(cache(n, d.cellCount, values))
                  else existing
                case _ => existing
            case (Some(d), _)
                if e.label == "multiLvlStrRef" && (d != prior ||
                  originals
                    .get(prior.sheet.folded)
                    .exists(a =>
                      updated
                        .get(d.sheet.folded)
                        .exists(b =>
                          !a.cells
                            .inRange(prior.range)
                            .map(c => (c.ref, c.value))
                            .sameElements(b.cells.inRange(d.range).map(c => (c.ref, c.value)))
                        )
                    )) =>
              // The multi-level cache compresses blank/repeated labels and is optional. Let the
              // application rebuild it from the new range with the source chart's grouping rules.
              None
            case _ => existing
          if rewritten == f.text && replacement == existing then e
          else
            e.copy(child = e.child.flatMap {
              case n: Elem if n eq f => Seq(f.copy(child = Seq(Text(rewritten))))
              case n: Elem if existing.contains(n) => replacement.toList
              case n => Seq(n)
            })
        case _ => e
    }
