package com.tjclp.xl.ooxml.worksheet

import scala.util.Try
import scala.xml.Elem

import cats.syntax.all.*
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.Dxf

/**
 * CT_AutoFilter columns shared with BIFF12. Preserve unmodeled Excel branches as the existing
 * range-only source overlay; never rebuild an unknown XML criterion by guessing its meaning.
 */
private[ooxml] object AutoFilterCodec:
  private def children(e: Elem) = e.child.collect { case c: Elem => c }.toVector
  private def attr(e: Elem, key: String) = e.attribute(key).map(_.text)
  private def flag(e: Elem, key: String, default: Boolean) =
    attr(e, key).fold(default)(s => s == "1" || s == "true")
  private def number(s: String) = Try(BigDecimal(s)).toOption
  private def token(s: String) = s.headOption.fold("")(c => c.toLower.toString + s.drop(1))
  private def decimal(n: BigDecimal) = n.bigDecimal.stripTrailingZeros.toPlainString

  def read(e: Elem, dxfs: Vector[Option[Dxf]] = Vector.empty): Option[AutoFilterState] =
    parseAutoFilterRef(e).map { r =>
      val cols = children(e).filter(_.label == "filterColumn").traverse(column(_, dxfs))
      cols
        .filter(c =>
          c.nonEmpty && c.distinctBy(_.colId).size == c.size && c
            .forall(x => x.colId >= 0 && x.colId < r.width)
        )
        .fold[AutoFilterState](AutoFilterState.Ranged(r))(AutoFilterState.Filtered(r, _))
    }

  private def column(e: Elem, dxfs: Vector[Option[Dxf]]): Option[FilterColumn] = for
    id <- attr(e, "colId").flatMap(_.toIntOption)
    k <- children(e) match
      case Vector() => Some(FilterCriteria.All)
      case Vector(v) if v.label == "filters" && !v.attributes.asAttrMap.contains("calendarType") =>
        val xs = children(v)
        for
          _ <- Option.when(xs.forall(i => i.label == "filter" || i.label == "dateGroupItem"))(())
          names <- xs.filter(_.label == "filter").traverse(attr(_, "val"))
          dates <- xs.filter(_.label == "dateGroupItem").traverse(date)
        yield FilterCriteria.Values(names, flag(v, "blank", false), dates)
      case Vector(v) if v.label == "customFilters" =>
        children(v)
          .traverse { p =>
            for
              _ <- Option.when(p.label == "customFilter")(())
              op <- FilterCompareOp.values.find(o =>
                token(o.toString) == attr(p, "operator").getOrElse("equal")
              )
              raw <- attr(p, "val")
              operand =
                if raw.isEmpty && op == FilterCompareOp.Equal then FilterOperand.Blanks
                else if raw.isEmpty && op == FilterCompareOp.NotEqual then FilterOperand.NonBlanks
                else
                  number(raw)
                    .map(FilterOperand.Number.apply)
                    .getOrElse(raw.toLowerCase(java.util.Locale.ROOT) match
                      case "true" => FilterOperand.Bool(true);
                      case "false" => FilterOperand.Bool(false);
                      case _ => FilterOperand.Text(raw))
            yield CustomFilter(op, operand)
          }
          .filter(fs => fs.nonEmpty && fs.size <= 2)
          .map(FilterCriteria.Custom(_, flag(v, "and", false)))
      case Vector(v) if v.label == "top10" =>
        attr(v, "val")
          .flatMap(number)
          .map(
            FilterCriteria.Top10(
              _,
              flag(v, "top", true),
              flag(v, "percent", false),
              attr(v, "filterVal").flatMap(number)
            )
          )
      case Vector(v) if v.label == "dynamicFilter" =>
        attr(v, "type")
          .flatMap(s => DynamicFilterKind.values.find(_.xmlToken == s))
          .map(
            FilterCriteria
              .Dynamic(_, attr(v, "val").flatMap(number), attr(v, "maxVal").flatMap(number))
          )
      case Vector(v) if v.label == "colorFilter" =>
        attr(v, "dxfId")
          .flatMap(_.toIntOption)
          .filter(_ >= 0)
          .map(i => FilterCriteria.ColorFilter(i, flag(v, "cellColor", true), dxfs.lift(i).flatten))
      case Vector(v) if v.label == "iconFilter" =>
        for
          t <- attr(v, "iconSet").flatMap(s => FilterIconSet.values.find(_.xmlToken == s))
          i = attr(v, "iconId").flatMap(_.toIntOption).getOrElse(-1)
        yield FilterCriteria.IconFilter(t, i)
      case _ => None
  yield FilterColumn(id, k, flag(e, "hiddenButton", false), flag(e, "showButton", true))

  private val units = Vector("year", "month", "day", "hour", "minute", "second")
  private def date(e: Elem) = for
    g <- attr(e, "dateTimeGrouping").flatMap(s =>
      FilterDatePart.values.find(p => token(p.toString) == s)
    )
    fs <- units.take(g.ordinal + 1).traverse(n => attr(e, n).flatMap(_.toIntOption))
  yield FilterDateGroup(
    g,
    fs(0),
    fs.lift(1).getOrElse(1),
    fs.lift(2).getOrElse(1),
    fs.lift(3).getOrElse(0),
    fs.lift(4).getOrElse(0),
    fs.lift(5).getOrElse(0)
  )

  def dxfs(state: Option[AutoFilterState]): Vector[Dxf] = state match
    case Some(AutoFilterState.Filtered(_, cs)) =>
      cs.collect { case FilterColumn(_, FilterCriteria.ColorFilter(_, _, Some(d)), _, _) => d }
    case _ => Vector.empty

  def remap(state: Option[AutoFilterState], ids: Map[Dxf, Int]): Option[AutoFilterState] =
    state.map {
      case AutoFilterState.Filtered(r, cols) =>
        AutoFilterState.Filtered(
          r,
          cols.map { c =>
            c.criterion match
              case FilterCriteria.ColorFilter(old, fill, Some(d)) =>
                c.copy(criterion = FilterCriteria.ColorFilter(ids.getOrElse(d, old), fill, Some(d)))
              case _ => c
          }
        )
      case other => other
    }

  def merge(e: Option[Elem], filtered: AutoFilterState.Filtered): Elem =
    val previous = e.toList
      .flatMap(children)
      .filter(_.label == "filterColumn")
      .flatMap(n => column(n, Vector.empty).map(c => c.colId -> (c, n)))
      .toMap
    val cols = filtered.columns.sortBy(_.colId).map { c =>
      val cmp = c.criterion match
        case FilterCriteria.ColorFilter(id, fill, _) =>
          c.copy(criterion = FilterCriteria.ColorFilter(id, fill))
        case _ => c
      previous.get(c.colId).collect { case (v, n) if v == cmp => n }.getOrElse(encode(c))
    }
    e match
      case Some(source) =>
        setOrRemoveAttr(source, "ref", Some(filtered.ref.toA1))
          .copy(child = cols ++ children(source).filterNot(_.label == "filterColumn"))
      case None => XmlUtil.elem("autoFilter", "ref" -> filtered.ref.toA1)(cols*)

  private def encode(c: FilterColumn): Elem =
    def simple(tag: String, attrs: (String, String)*) = XmlUtil.elem(tag, attrs*)()
    val nodes = c.criterion match
      case FilterCriteria.All => Vector.empty
      case FilterCriteria.Values(values, blank, dates) =>
        val ds = dates.map { d =>
          val attributes = units
            .zip(Vector(d.year, d.month, d.day, d.hour, d.minute, d.second))
            .take(d.by.ordinal + 1)
            .map((k, v) => k -> v.toString)
          simple("dateGroupItem", (attributes :+ ("dateTimeGrouping" -> token(d.by.toString)))*)
        }
        Vector(
          XmlUtil.elem("filters", Option.when(blank)("blank" -> "1").toList*)(
            (values.map(s => simple("filter", "val" -> s)) ++ ds)*
          )
        )
      case FilterCriteria.Custom(fs, and) =>
        val children = fs.map { f =>
          val s = f.value match
            case FilterOperand.Text(v) => v;
            case FilterOperand.Number(n) => decimal(n);
            case FilterOperand.Bool(v) => if v then "TRUE" else "FALSE"
            case FilterOperand.Blanks | FilterOperand.NonBlanks => ""
          simple("customFilter", "operator" -> token(f.operator.toString), "val" -> s)
        }
        Vector(XmlUtil.elem("customFilters", Option.when(and)("and" -> "1").toList*)(children*))
      case FilterCriteria.Top10(n, top, pct, v) =>
        Vector(
          simple(
            "top10",
            (Vector(
              "val" -> decimal(n),
              "top" -> (if top then "1" else "0"),
              "percent" -> (if pct then "1" else "0")
            ) ++ v.map(x => "filterVal" -> decimal(x)).toList)*
          )
        )
      case FilterCriteria.Dynamic(t, v, m) =>
        Vector(
          simple(
            "dynamicFilter",
            (Vector("type" -> t.xmlToken) ++ v.map(x => "val" -> decimal(x)).toList ++ m
              .map(x => "maxVal" -> decimal(x))
              .toList)*
          )
        )
      case FilterCriteria.ColorFilter(id, fill, _) =>
        Vector(
          simple("colorFilter", "dxfId" -> id.toString, "cellColor" -> (if fill then "1" else "0"))
        )
      case FilterCriteria.IconFilter(icon, id) =>
        Vector(
          simple(
            "iconFilter",
            (Vector("iconSet" -> icon.xmlToken) ++ Option
              .when(id >= 0)("iconId" -> id.toString)
              .toList)*
          )
        )
    val attributes = Vector("colId" -> c.colId.toString) ++ Option
      .when(c.hiddenButton)("hiddenButton" -> "1")
      .toList ++ Option.unless(c.showButton)("showButton" -> "0").toList
    XmlUtil.elem("filterColumn", attributes*)(nodes*)
