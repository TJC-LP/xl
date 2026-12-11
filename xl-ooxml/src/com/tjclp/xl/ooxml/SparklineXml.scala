package com.tjclp.xl.ooxml

import scala.util.boundary, boundary.break
import scala.util.Try
import scala.xml.{
  Elem,
  NamespaceBinding,
  Node,
  Text,
  TopScope,
  PrefixedAttribute,
  UnprefixedAttribute,
  Null
}

import cats.syntax.all.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.charts.*
import com.tjclp.xl.error.{XLError, XLResult}

/** The Office 2010 worksheet sparkline extension, MS-XLSX sections 2.6.7 and 2.6.9. */
private[xl] object SparklineXml:
  val uri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
  val ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val xm = "http://schemas.microsoft.com/office/excel/2006/main"
  private val xr2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
  private val colors = SparklineColorRole.values.toVector.map(r => ("color" + r.toString) -> r)
  private val options = Vector(
    "markers" -> SparklineOption.Markers,
    "high" -> SparklineOption.High,
    "low" -> SparklineOption.Low,
    "first" -> SparklineOption.First,
    "last" -> SparklineOption.Last,
    "negative" -> SparklineOption.Negative,
    "displayXAxis" -> SparklineOption.DisplayAxis,
    "displayHidden" -> SparklineOption.DisplayHidden,
    "rightToLeft" -> SparklineOption.RightToLeft
  )
  private def inherit(local: NamespaceBinding, parent: NamespaceBinding): NamespaceBinding =
    if local eq TopScope then parent
    else if local eq parent then local
    else
      val tail = inherit(local.parent, parent)
      if Option(tail.getURI(local.prefix)) == Option(local.uri) then tail
      else NamespaceBinding(local.prefix, local.uri, tail)
  // Preserved worksheet subtrees hoist their bindings to the subtree root. Resolve names
  // against the effective scope instead of assuming every Scala XML child repeats it.
  private def children(n: Node): Vector[Elem] =
    n.child.collect { case e: Elem => e.copy(scope = inherit(e.scope, n.scope)) }.toVector
  def matches(ext: Elem): Boolean = ext.label == "ext" && (ext \@ "uri").equalsIgnoreCase(uri)
  def read(root: Elem): XLResult[Vector[SparklineGroup]] = readList(
    children(root).find(_.label == "extLst")
  )
  def readList(
    previous: Option[Elem],
    inherited: NamespaceBinding = TopScope
  ): XLResult[Vector[SparklineGroup]] =
    previous.toList
      .map(e => e.copy(scope = inherit(e.scope, inherited)))
      .flatMap(children)
      .filter(matches) match
      case Nil => Right(Vector.empty)
      case List(e) => Right(accepted(e).flatMap(_._2))
      // Two sparkline extensions: neither is modelled, both ride verbatim.
      case _ => Right(Vector.empty)

  /**
   * Every source group in document order, with its model when the model can hold it. A group the
   * model cannot represent (a CT_Color `auto`, an unknown type, a location another group already
   * claims, anything [[SparklineGroup.validate]] refuses) is not modelled: it is never a read
   * failure, it rides as source XML, and the modelled groups always pass the writer's validation.
   */
  private def accepted(ext: Elem): Vector[(Elem, Option[SparklineGroup])] =
    val lists = children(ext).filter(named(_, "sparklineGroups"))
    val nodes = lists.flatMap(children).filter(named(_, "sparklineGroup"))
    if lists.size != 1 then nodes.map(_ -> None)
    else
      nodes
        .foldLeft((Set.empty[ARef], Vector.empty[(Elem, Option[SparklineGroup])])) {
          case ((seen, out), node) =>
            group(node).toOption.filter(g =>
              SparklineGroup.validate(Vector(g)).isRight &&
                g.sparklines.forall(l => !seen(l.location))
            ) match
              case Some(g) => (seen ++ g.sparklines.map(_.location), out :+ (node -> Some(g)))
              case None => (seen, out :+ (node -> None))
        }
        ._2

  private def named(node: Elem, label: String): Boolean =
    node.namespace == ns && node.label == label

  private def sourceGroups(extension: Elem): Vector[Elem] =
    children(extension)
      .filter(named(_, "sparklineGroups"))
      .flatMap(children)
      .filter(named(_, "sparklineGroup"))

  /**
   * Changing an opaque group would lose the extra properties or attach them to the wrong group.
   * Unchanged groups can retain their original XML even when a neighbor changes.
   */
  def checkSourceEdit(
    previous: Option[Elem],
    next: Vector[SparklineGroup],
    sheet: String
  ): XLResult[Unit] =
    if next.isEmpty || readList(previous).contains(next) then Right(())
    else
      // Unmodelled groups ride verbatim (see overlay); only a modelled group with extra fields
      // would lose them when it changes.
      val opaqueChanged = previous.toList
        .flatMap(children)
        .filter(matches)
        .flatMap(accepted)
        .collectFirst {
          case (old, Some(g)) if unsupported(old).nonEmpty && !next.contains(g) => old
        }
      opaqueChanged match
        case None => Right(())
        case Some(old) =>
          Left(
            XLError.UnsupportedCapability(
              "edit sparkline groups",
              sheet,
              "source group contains " + unsupported(old).mkString(", ")
            )
          )

  /** Retain unrelated extensions, list attributes, and the physical markup of unchanged groups. */
  def overlay(previous: Option[Elem], next: Vector[SparklineGroup]): Option[Elem] =
    if readList(previous).contains(next) then previous
    else
      val base = previous.getOrElse(XmlUtil.elem("extLst")())
      val original = children(base).find(matches)
      val sources = original.fold(Vector.empty[(Elem, Option[SparklineGroup])])(accepted)
      val replacement = Option
        .when(next.nonEmpty || sources.exists(_._2.isEmpty)) {
          val fresh = extension(next, base.scope)
          original.fold(fresh) { old =>
            val existing = sources.collect { case (node, Some(g)) => g -> node }.toMap
            val nodes =
              next.zip(sourceGroups(fresh)).map((model, node) => existing.getOrElse(model, node))
            // Modelled groups take the model's groups in order; unmodelled ones stay in place.
            val modelled = sources.iterator.map(_._2.isDefined)
            val remaining = nodes.iterator
            val revised = children(old).map { child =>
              if !named(child, "sparklineGroups") then child
              else
                val content = children(child).flatMap { originalGroup =>
                  if !named(originalGroup, "sparklineGroup") then List(originalGroup)
                  else if modelled.nextOption().getOrElse(true) then remaining.nextOption().toList
                  else List(originalGroup)
                }
                child.copy(child = content ++ remaining)
            }
            old.copy(child = revised)
          }
        }
        .toList
      val at = base.child.indexWhere { case e: Elem => matches(e); case _ => false }
      val updated =
        if at < 0 then base.child ++ replacement else base.child.patch(at, replacement, 1)
      Option.when(updated.exists(_.isInstanceOf[Elem]))(base.copy(child = updated))

  def groups(ext: Elem): XLResult[Vector[SparklineGroup]] =
    children(ext).filter(named(_, "sparklineGroups")) match
      case Vector(list) => children(list).filter(named(_, "sparklineGroup")).traverse(group)
      case _ => Left(XLError.InvalidWorkbook("invalid sparkline group container"))

  /** Return individual unknown fields for strict cross-format conversion. */
  def unsupported(ext: Elem): Vector[String] =
    val colorNames = colors.map(_._1).toSet
    val groupAttrs = Set(
      "type",
      "lineWeight",
      "displayEmptyCellsAs",
      "manualMax",
      "manualMin",
      "minAxisType",
      "maxAxisType",
      "dateAxis"
    ) ++ options.map(_._1)
    def inspect(e: Elem): Vector[String] =
      val (attrs, childrenAllowed) = e.label match
        case "ext" => (Set("uri"), Set("sparklineGroups"))
        case "sparklineGroups" => (Set.empty[String], Set("sparklineGroup"))
        case "sparklineGroup" => (groupAttrs, colorNames ++ Set("sparklines", "f"))
        case "sparklines" => (Set.empty[String], Set("sparkline"))
        case "sparkline" => (Set.empty[String], Set("f", "sqref"))
        case n if colorNames(n) => (Set("indexed", "rgb", "theme", "tint"), Set.empty[String])
        case _ => (Set.empty[String], Set.empty[String])
      val extra = e.attributes.asAttrMap.keysIterator
        .filterNot { a =>
          attrs(a) || (e.label == "sparklineGroup" && a.endsWith(":uid") && Option(
            e.scope.getURI(a.dropRight(4))
          ).contains(xr2))
        }
        .map(a => s"sparkline ${e.label} attribute $a")
        .toVector
      extra ++ children(e).flatMap { c =>
        val namespace = if c.label == "f" || c.label == "sqref" then xm else ns
        if !childrenAllowed(c.label) || c.namespace != namespace then
          Vector(s"sparkline ${e.label} child ${c.label}")
        else inspect(c)
      }
    (inspect(ext) ++ accepted(ext).zipWithIndex.collect { case ((_, None), i) =>
      s"sparkline group ${i + 1} cannot be represented"
    }).distinct

  private def group(e: Elem): XLResult[SparklineGroup] = boundary:
    def bad(s: String): Nothing = break(Left(XLError.InvalidWorkbook("sparkline group: " + s)))
    if e.label != "sparklineGroup" || e.namespace != ns then bad("unexpected group element")
    def text(n: Elem, a: String) = n.attribute(a).map(_.text)
    def bool(a: String) = text(e, a).getOrElse("0") match
      case "1" | "true" => true
      case "0" | "false" => false
      case other => bad(s"invalid $a=$other")
    def number(n: Elem, a: String, default: Double) =
      text(n, a).fold(default)(_.toDoubleOption.filter(_.isFinite).getOrElse(bad("invalid " + a)))
    def limit(prefix: String) = text(e, prefix + "AxisType").getOrElse("individual") match
      case "individual" => SparklineLimit.Individual
      case "group" => SparklineLimit.Group
      case "custom" =>
        SparklineLimit.Custom(number(e, if prefix == "min" then "manualMin" else "manualMax", 0))
      case x => bad("invalid axis type " + x)
    def color(n: Elem): SparklineColor =
      val tint = number(n, "tint", 0)
      if tint < -1 || tint > 1 then bad("invalid color tint")
      def index(k: String, max: Int) = (n \@ k).toIntOption
        .filter(i => i >= 0 && i <= max)
        .getOrElse(bad("invalid " + k + " color"))
      val ink = Vector("rgb", "indexed", "theme").filter(n.attribute(_).isDefined) match
        case Vector("rgb") =>
          val a = n \@ "rgb"
          val raw = if a.length == 6 then "FF" + a else a
          if raw.length != 8 then bad("invalid RGB color")
          SparklineInk.Rgb(
            Try(java.lang.Long.parseLong(raw, 16).toInt).toOption
              .getOrElse(bad("invalid RGB color"))
          )
        case Vector("indexed") => SparklineInk.Indexed(index("indexed", 255))
        case Vector("theme") => SparklineInk.Theme(index("theme", 11))
        case _ => bad("expected one sparkline color source")
      SparklineColor(ink, tint)
    val cs = children(e)
    val container = cs.filter(n => n.namespace == ns && n.label == "sparklines") match
      case Vector(node) => node
      case _ => bad("expected one sparkline list")
    val lines = children(container).filter(named(_, "sparkline")).map { line =>
      if line.label != "sparkline" || line.namespace != ns then
        bad("unexpected sparkline list item")
      val data = children(line)
      val loc = data.filter(n => n.namespace == xm && n.label == "sqref") match
        case Vector(n) => ARef.parse(n.text.trim).fold(s => bad(s), identity)
        case _ => bad("invalid sparkline location")
      val refs = data.filter(n => n.namespace == xm && n.label == "f")
      if refs.size > 1 then bad("duplicate sparkline data source")
      Sparkline(loc, refs.headOption.map(_.text))
    }
    if lines.isEmpty || lines.distinctBy(_.location).size != lines.size then
      bad("empty or duplicate sparkline locations")
    val k = text(e, "type").getOrElse("line") match
      case "line" => SparklineType.Line
      case "column" => SparklineType.Column
      case "stacked" => SparklineType.Stacked
      case other => bad("unknown sparkline type " + other)
    val blanks = text(e, "displayEmptyCellsAs").getOrElse("zero") match
      case "zero" => SparklineEmptyCells.Zero
      case "gap" => SparklineEmptyCells.Gap
      case "span" => SparklineEmptyCells.Span
      case other => bad("invalid empty cell behavior " + other)
    val weight = number(e, "lineWeight", 0.75)
    if weight < 0 || weight > 1584 then bad("line weight is outside 0..1584")
    val dates = cs.filter(n => n.namespace == xm && n.label == "f")
    if dates.size > 1 || (bool("dateAxis") != dates.nonEmpty) then
      bad("inconsistent date axis range")
    val palette = colors.flatMap { (tag, role) =>
      cs.filter(n => n.namespace == ns && n.label == tag) match
        case Vector(n) => Some(role -> color(n))
        case Vector() => None
        case _ => bad("duplicate " + tag)
    }.toMap
    Right(
      SparklineGroup(
        lines,
        k,
        blanks,
        weight,
        limit("min"),
        limit("max"),
        dates.headOption.map(_.text),
        options.collect { case (key, flag) if bool(key) => flag }.toSet,
        palette,
        e.attribute(xr2, "uid").map(_.text)
      )
    )

  def extension(groups: Vector[SparklineGroup], scope: NamespaceBinding): Elem =
    val nsScope =
      NamespaceBinding("x14", ns, NamespaceBinding("xm", xm, NamespaceBinding("xr2", xr2, scope)))
    def node(
      prefix: String,
      label: String,
      attrs: Vector[(String, String)],
      child: Seq[Node]
    ): Elem =
      val a = attrs.foldRight(Null: scala.xml.MetaData) { case ((name, v), tail) =>
        if name == "xr2:uid" then new PrefixedAttribute("xr2", "uid", v, tail)
        else new UnprefixedAttribute(name, v, tail)
      }
      Elem(prefix, label, a, nsScope, true, child*)
    def optAttr(key: String, b: Boolean) = Option.when(b)(key -> "1").toList
    def lim(key: String, range: SparklineLimit): List[(String, String)] = range match
      case SparklineLimit.Individual => Nil
      case SparklineLimit.Group => List(key + "AxisType" -> "group")
      case SparklineLimit.Custom(value) =>
        List(
          key + "AxisType" -> "custom",
          (if key == "min" then "manualMin" else "manualMax") -> value.toString
        )
    val children = groups.map { g =>
      val attrs = Vector(
        "type" -> g.kind.toString.toLowerCase(java.util.Locale.ROOT),
        "lineWeight" -> g.lineWeight.toString,
        "displayEmptyCellsAs" -> g.emptyCells.toString.toLowerCase(java.util.Locale.ROOT)
      ) ++
        optAttr("dateAxis", g.dates.nonEmpty) ++ lim("min", g.minimum) ++ lim("max", g.maximum) ++
        options.flatMap((key, v) => optAttr(key, g.options(v))) ++ g.revisionUid.map("xr2:uid" -> _)
      val palette = colors.flatMap { (name, role) =>
        g.colors.get(role).map { c =>
          val ink = c.ink match
            case SparklineInk.Rgb(argb) => "rgb" -> f"$argb%08X"
            case SparklineInk.Theme(index) => "theme" -> index.toString
            case SparklineInk.Indexed(index) => "indexed" -> index.toString
          node("x14", name, Vector(ink) ++ Option.when(c.tint != 0)("tint" -> c.tint.toString), Nil)
        }
      }
      def formula(value: String) = node("xm", "f", Vector.empty, Seq(Text(value)))
      val lines = g.sparklines.map { s =>
        node(
          "x14",
          "sparkline",
          Vector.empty,
          s.source.map(formula).toList :+ node(
            "xm",
            "sqref",
            Vector.empty,
            Seq(Text(s.location.toA1))
          )
        )
      }
      node(
        "x14",
        "sparklineGroup",
        attrs,
        palette ++ g.dates.map(formula).toList :+ node("x14", "sparklines", Vector.empty, lines)
      )
    }
    XmlUtil
      .elem("ext", "uri" -> uri)(node("x14", "sparklineGroups", Vector.empty, children))
      .copy(scope = scope)
