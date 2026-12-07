package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, Node, Text, UnprefixedAttribute}
import com.tjclp.xl.charts.Chart
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.chart.{ChartCaches, OoxmlChart}
import com.tjclp.xl.workbooks.Workbook

/**
 * Overlay the projected chart properties on the original DrawingML (including axis formatting, plot
 * background, print settings, creation IDs and title typography).
 */
private[xlsb] object XlsbChartOverlay:
  private def elements(e: Elem) = e.child.collect { case n: Elem => n }
  private def child(e: Elem, name: String) =
    elements(e).find(n => n.label == name && n.namespace == XmlUtil.nsChart)
  private val chartOrder = Vector(
    "title",
    "autoTitleDeleted",
    "pivotFmts",
    "view3D",
    "floor",
    "sideWall",
    "backWall",
    "plotArea",
    "legend",
    "plotVisOnly",
    "dispBlanksAs",
    "showDLblsOverMax",
    "extLst"
  )
  private val areaOrder = Vector(
    "layout",
    "barChart",
    "lineChart",
    "pieChart",
    "catAx",
    "dateAx",
    "serAx",
    "valAx",
    "dTable",
    "spPr",
    "extLst"
  )
  private val groupOrder = Vector(
    "barDir",
    "grouping",
    "varyColors",
    "ser",
    "dLbls",
    "gapWidth",
    "overlap",
    "serLines",
    "marker",
    "smooth",
    "axId",
    "extLst"
  )
  private val seriesOrder = Vector(
    "idx",
    "order",
    "tx",
    "spPr",
    "invertIfNegative",
    "pictureOptions",
    "marker",
    "dPt",
    "dLbls",
    "trendline",
    "errBars",
    "cat",
    "val",
    "shape",
    "smooth",
    "extLst"
  )

  private def updated(
    parent: Elem,
    labels: Set[String],
    newChildren: Seq[Elem],
    order: Vector[String]
  ): Elem =
    val target = parent.child.indexWhere {
      case e: Elem => labels(e.label) && e.namespace == XmlUtil.nsChart; case _ => false
    }
    val before =
      if target >= 0 then target
      else
        val rank = order.indexWhere(labels)
        val next = parent.child.indexWhere {
          case e: Elem => order.indexOf(e.label) > rank && e.namespace == XmlUtil.nsChart;
          case _ => false
        }
        if next < 0 then parent.child.size else next
    val tail = parent.child.drop(before).filterNot {
      case e: Elem => labels(e.label) && e.namespace == XmlUtil.nsChart; case _ => false
    }
    parent.copy(child = parent.child.take(before) ++ newChildren ++ tail)

  private def replace(e: Elem, name: String, fresh: Elem, order: Vector[String]): Elem =
    updated(
      e,
      Set(name),
      elements(fresh).filter(n => n.label == name && n.namespace == XmlUtil.nsChart),
      order
    )

  private def numbered(e: Elem, label: String, n: Long): Elem =
    val node = child(e, label).toList.map(c =>
      c % new UnprefixedAttribute("val", n.toString, c.attributes.remove("val"))
    )
    updated(e, Set(label), node, seriesOrder)

  private def typedTitle(source: Elem, title: String): Elem =
    var first = true
    def visit(e: Elem): Elem =
      if e.label == "t" && e.namespace == XmlUtil.nsDrawingMain then
        val value = if first then title else ""; first = false; e.copy(child = Seq(Text(value)))
      else e.copy(child = e.child.map { case c: Elem => visit(c); case x => x })
    visit(source)

  def fresh(model: Chart, wb: Workbook): XLResult[Elem] =
    XmlSecurity.parseSafe(
      XmlUtil.compact(OoxmlChart(model, ChartCaches.resolve(wb, model)).toXml),
      "generated chart"
    )

  def patch(path: String, source: Elem, old: Chart, model: Chart, wb: Workbook): XLResult[Elem] =
    if old == model then Right(source)
    else
      for
        canonical <- fresh(model, wb)
        c <- child(source, "chart").toRight(XLError.ParseError(path, "missing chart"))
        n <- child(canonical, "chart").toRight(XLError.ParseError(path, "missing generated chart"))
        changedPlot <-
          if old.chartType == model.chartType && old.series == model.series then Right(c)
          else
            for
              plot <- child(c, "plotArea").toRight(XLError.ParseError(path, "missing plot area"))
              newPlot <- child(n, "plotArea").toRight(
                XLError.ParseError(path, "missing generated plot area")
              )
              merged <- plotEdit(path, plot, newPlot, old, model)
            yield updated(c, Set("plotArea"), Seq(merged), chartOrder)
        titled =
          if old.title == model.title then changedPlot
          else
            val adjusted = (child(changedPlot, "title"), model.title) match
              case (Some(t), Some(s)) =>
                updated(changedPlot, Set("title"), Seq(typedTitle(t, s)), chartOrder)
              case _ => replace(changedPlot, "title", n, chartOrder)
            replace(adjusted, "autoTitleDeleted", n, chartOrder)
        full =
          if old.legend == model.legend then titled
          else
            (child(titled, "legend"), child(n, "legend")) match
              case (Some(l), Some(f)) =>
                val order =
                  Vector("legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst")
                updated(
                  titled,
                  Set("legend"),
                  Seq(replace(replace(l, "legendPos", f, order), "overlay", f, order)),
                  chartOrder
                )
              case _ => replace(titled, "legend", n, chartOrder)
      yield updated(
        source,
        Set("chart"),
        Seq(full),
        Vector(
          "date1904",
          "lang",
          "roundedCorners",
          "style",
          "clrMapOvr",
          "pivotSource",
          "protection",
          "chart",
          "spPr",
          "txPr",
          "externalData",
          "printSettings",
          "userShapes",
          "extLst"
        )
      )

  private def plotEdit(path: String, p: Elem, f: Elem, old: Chart, next: Chart): XLResult[Elem] =
    val groupNames = Set("barChart", "lineChart", "pieChart")
    for
      group <- elements(p)
        .find(x => groupNames(x.label))
        .toRight(XLError.ParseError(path, "missing plot group"))
      n <- elements(f)
        .find(x => groupNames(x.label))
        .toRight(XLError.ParseError(path, "missing generated plot group"))
      result <-
        if group.label != n.label then
          // Changing the chart family replaces the group and its axes, while plot-area/outer style rides.
          val labels = groupNames ++ Set("catAx", "dateAx", "serAx", "valAx")
          Right(updated(p, labels, elements(f).filter(x => labels(x.label)), areaOrder))
        else
          val originals = elements(group).filter(_.label == "ser").toVector
          val output = elements(n).filter(_.label == "ser").toVector
          if originals.size != old.series.size || output.size != next.series.size then
            Left(XLError.ParseError(path, "chart series count changed in the source"))
          else
            val assigned = XlsbObjectMatching.assign(old.series, next.series)((a, b) =>
              a.name.isDefined && a.name == b.name || a.values == b.values
            )
            val maxId = originals
              .flatMap(child(_, "idx").flatMap(_.attribute("val")).flatMap(_.text.toLongOption))
              .maxOption
              .getOrElse(-1L)
            val series = output.zipWithIndex.map { (generated, i) =>
              assigned(i) match
                case None => numbered(generated, "idx", maxId + i + 1)
                case Some(j) =>
                  val a = old.series(j); val b = next.series(i); val raw = originals(j)
                  val edits = Vector(
                    "tx" -> (a.name != b.name),
                    "spPr" -> (a.fill != b.fill),
                    "dPt" -> (a.pointFills != b.pointFills),
                    "cat" -> (a.categories != b.categories),
                    "val" -> (a.values != b.values)
                  )
                  val fields = edits.foldLeft(raw) { case (e, (tag, changed)) =>
                    if changed then replace(e, tag, generated, seriesOrder) else e
                  }
                  if i == j then fields else numbered(fields, "order", i)
            }
            val withSeries = updated(group, Set("ser"), series, groupOrder)
            val changed =
              if old.chartType == next.chartType then withSeries
              else
                Vector("barDir", "grouping", "overlap").foldLeft(withSeries)((e, tag) =>
                  replace(e, tag, n, groupOrder)
                )
            Right(updated(p, Set(group.label), Vector(changed), areaOrder))
    yield result

private[xlsb] object XlsbObjectMatching:
  /** Reserve exact matches first, so an insertion cannot consume a later, unchanged object. */
  def assign[A](old: Vector[A], desired: Vector[A])(same: (A, A) => Boolean): Vector[Option[Int]] =
    val remaining = scala.collection.mutable.BitSet.fromSpecific(old.indices)
    val byValue = scala.collection.mutable.Map.from(
      old.zipWithIndex
        .groupMap(_._1)(_._2)
        .view
        .mapValues(scala.collection.mutable.Queue.from)
        .toMap
    )
    val exact = desired.map(x =>
      byValue.get(x).flatMap(_.dequeueFirst(_ => true)).map(i => { remaining -= i; i })
    )
    desired.indices.toVector.map { i =>
      exact(i).orElse {
        val possible = remaining.iterator.filter(j => same(old(j), desired(i))).take(2).toVector
        val candidate = possible match
          case Vector(j) => Some(j)
          case _ => None
        candidate.map(j => { remaining -= j; j })
      }
    }
