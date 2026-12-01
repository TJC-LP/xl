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
private[xl] object AutoFilterCodec:
  // Preserved worksheet fragments hoist their used prefix declarations onto the root.
  // Carry that scope while walking a detached filter column, including mc:Choice@Requires.
  private[worksheet] def children(e: Elem): Vector[Elem] = e.child.collect { case c: Elem =>
    if c.scope == scala.xml.TopScope && e.scope != scala.xml.TopScope then c.copy(scope = e.scope)
    else c
  }.toVector
  private def attr(e: Elem, key: String) = e.attribute(key).map(_.text)
  private def flag(e: Elem, key: String, default: Boolean) =
    attr(e, key).fold(default)(s => s == "1" || s == "true")
  private def number(s: String) = Try(BigDecimal(s)).toOption
  private def token(s: String) = s.headOption.fold("")(c => c.toLower.toString + s.drop(1))
  private def filterText(value: String): String =
    val escaped = XmlUtil.escapeXstringAttr(value)
    val out = new StringBuilder
    escaped.codePoints().forEachOrdered { cp =>
      if cp < 32 && cp != 9 && cp != 10 && cp != 13 || cp >= 0xd800 && cp <= 0xdfff || cp == 0xfffe || cp == 0xffff
      then out.append(f"_x${cp}%04X_")
      else out.appendAll(Character.toChars(cp))
    }
    out.result()
  private def decimal(n: BigDecimal) = n.bigDecimal.stripTrailingZeros.toPlainString

  def read(e: Elem, dxfs: Vector[Option[Dxf]] = Vector.empty): Option[AutoFilterState] =
    parseAutoFilterRef(e).map { r =>
      val cols = children(e).filter(_.label == "filterColumn").flatMap(c => column(c, dxfs).toList)
      if cols.isEmpty || cols.distinctBy(_.colId).size != cols.size || !cols.forall(x =>
          x.colId >= 0 && x.colId < r.width
        )
      then AutoFilterState.Ranged(r)
      else AutoFilterState.Filtered(r, cols)
    }

  private val supported = Map(
    "autoFilter" -> Set("ref"),
    "filterColumn" -> Set("colId", "hiddenButton", "showButton"),
    "filters" -> Set("blank", "calendarType"),
    "filter" -> Set("val"),
    "dateGroupItem" -> Set("year", "month", "day", "hour", "minute", "second", "dateTimeGrouping"),
    "customFilters" -> Set("and"),
    "customFilter" -> Set("operator", "val"),
    "dynamicFilter" -> Set("type", "val", "maxVal"),
    "top10" -> Set("top", "percent", "val", "filterVal"),
    "colorFilter" -> Set("dxfId", "cellColor"),
    "iconFilter" -> Set("iconId", "iconSet")
  )
  private val booleanKeys =
    Set("hiddenButton", "showButton", "blank", "and", "top", "percent", "cellColor")
  private val shape = Map(
    "autoFilter" -> Set("filterColumn"),
    "filterColumn" -> Set(
      "filters",
      "customFilters",
      "dynamicFilter",
      "top10",
      "colorFilter",
      "iconFilter"
    ),
    "filters" -> Set("dateGroupItem", "filter"),
    "customFilters" -> Set("customFilter")
  )

  /** Report unsupported source semantics before creating a new opposite-format worksheet. */
  def conversionLosses(root: Elem): Vector[String] =
    def visit(e: Elem, location: String): Vector[String] =
      val attrs = e.attributes.asAttrMap
      val a = attrs.keysIterator
        .filterNot(supported.getOrElse(e.label, Set.empty))
        .map(k => s"$location attribute $k")
        .toVector
        .sorted
      val booleans = attrs.collect {
        case (k, v) if booleanKeys(k) && !Set("true", "false", "0", "1")(v) =>
          s"$location invalid $k"
      }.toVector
      val nested = children(e).flatMap { x =>
        val place =
          if x.label == "filterColumn" then s"autoFilter column ${attr(x, "colId").getOrElse("?")}"
          else s"$location/${x.label}"
        if e.label == "filterColumn" && x.label == "AlternateContent" && AutoFilterAlternates
            .parse(x, Vector.empty)
            .isDefined
        then Vector.empty
        else if !shape.getOrElse(e.label, Set.empty)(x.label) || x.namespace != e.namespace then
          Vector(s"unconverted $place")
        else visit(x, place)
      }
      val invalid =
        if e.label == "filterColumn" && column(e, Vector.empty).isEmpty then
          Vector(s"unconverted $location predicate")
        else Vector.empty
      a ++ booleans ++ nested ++ invalid
    val ids = children(root)
      .filter(_.label == "filterColumn")
      .flatMap(attr(_, "colId").flatMap(_.toIntOption))
    val bounds = parseAutoFilterRef(root)
    (visit(root, "autoFilter") ++ Option.when(
      bounds.isEmpty || ids.distinct.size != ids.size || ids.exists(i =>
        bounds.exists(r => i < 0 || i >= r.width)
      )
    )("invalid autoFilter range or column IDs")).distinct

  private[worksheet] def column(e: Elem, dxfs: Vector[Option[Dxf]]): Option[FilterColumn] = for
    id <- attr(e, "colId").flatMap(_.toIntOption)
    k <- children(e) match
      case Vector() => Some(FilterCriteria.All)
      case Vector(v) if v.label == "AlternateContent" => AutoFilterAlternates.parse(v, dxfs)
      case Vector(v) if v.label == "filters" && attr(v, "calendarType").forall(_ == "none") =>
        val xs = children(v)
        for
          _ <- Option.when(xs.forall(i => i.label == "filter" || i.label == "dateGroupItem"))(())
          names <- xs
            .filter(_.label == "filter")
            .traverse(i => attr(i, "val").map(XmlUtil.decodeXstring))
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
              raw <- attr(p, "val").map(XmlUtil.decodeXstring)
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
    val represented = filtered.columns.iterator.map(_.colId).toSet
    val opaque = e.toList
      .flatMap(children)
      .filter(n =>
        n.label == "filterColumn" && column(n, Vector.empty).isEmpty &&
          !attr(n, "colId").flatMap(_.toIntOption).exists(represented)
      )
    e match
      case Some(source) =>
        setOrRemoveAttr(source, "ref", Some(filtered.ref.toA1))
          .copy(child =
            (cols ++ opaque).sortBy(n =>
              attr(n, "colId").flatMap(_.toIntOption).getOrElse(Int.MaxValue)
            ) ++ children(source).filterNot(_.label == "filterColumn")
          )
      case None => XmlUtil.elem("autoFilter", "ref" -> filtered.ref.toA1)(cols*)

  private[worksheet] def encode(c: FilterColumn, modern: Boolean = false): Elem =
    def simple(tag: String, attrs: (String, String)*) = XmlUtil.elem(tag, attrs*)()
    val nodes = c.criterion match
      case k if !modern && FilterCriteria.requiresOffice2010(k) =>
        Vector(AutoFilterAlternates.element(FilterCriteria.Alternate(k, None)))
      case a: FilterCriteria.Alternate => Vector(AutoFilterAlternates.element(a))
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
            (values.map(s => simple("filter", "val" -> filterText(s))) ++ ds)*
          )
        )
      case FilterCriteria.Custom(fs, and) =>
        val children = fs.map { f =>
          val s = f.value match
            case FilterOperand.Text(v) => v;
            case FilterOperand.Number(n) => decimal(n);
            case FilterOperand.Bool(v) => if v then "TRUE" else "FALSE"
            case FilterOperand.Blanks | FilterOperand.NonBlanks => ""
          simple("customFilter", "operator" -> token(f.operator.toString), "val" -> filterText(s))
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
