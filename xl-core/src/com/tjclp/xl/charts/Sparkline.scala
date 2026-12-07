package com.tjclp.xl.charts

import com.tjclp.xl.addressing.{ARef, Anchor, Column, Row, SheetName}

/** The destination cell and the single-row/column reference or defined name supplying its data. */
final case class Sparkline(location: ARef, source: Option[String]) derives CanEqual

enum SparklineType derives CanEqual:
  case Line, Column, Stacked

enum SparklineEmptyCells derives CanEqual:
  case Zero, Gap, Span

enum SparklineLimit derives CanEqual:
  case Individual, Group
  case Custom(value: Double)

/** The switches that have independent flags in a native sparkline group. */
enum SparklineOption derives CanEqual:
  case Markers, High, Low, First, Last, Negative, DisplayAxis, DisplayHidden, RightToLeft

enum SparklineColorRole derives CanEqual:
  case Series, Negative, Axis, Markers, First, Last, High, Low

enum SparklineInk derives CanEqual:
  case Rgb(argb: Int)
  case Indexed(index: Int)
  case Theme(index: Int)

final case class SparklineColor(ink: SparklineInk, tint: Double = 0.0) derives CanEqual

/** Sparklines share axis scales, colors and rendering options within one worksheet group. */
final case class SparklineGroup(
  sparklines: Vector[Sparkline],
  kind: SparklineType = SparklineType.Line,
  emptyCells: SparklineEmptyCells = SparklineEmptyCells.Zero,
  lineWeight: Double = 0.75,
  minimum: SparklineLimit = SparklineLimit.Individual,
  maximum: SparklineLimit = SparklineLimit.Individual,
  dates: Option[String] = None,
  options: Set[SparklineOption] = Set.empty,
  colors: Map[SparklineColorRole, SparklineColor] = Map.empty,
  revisionUid: Option[String] = None
) derives CanEqual

object SparklineGroup:
  def validate(groups: Vector[SparklineGroup]): com.tjclp.xl.error.XLResult[Unit] =
    val locations = groups.flatMap(_.sparklines.map(_.location))
    def finite(limit: SparklineLimit) = limit match
      case SparklineLimit.Custom(value) => value.isFinite
      case _ => true
    def validColor(c: SparklineColor) =
      c.tint.isFinite && c.tint >= -1 && c.tint <= 1 && (c.ink match
        case SparklineInk.Theme(i) => i >= 0 && i <= 11
        case SparklineInk.Indexed(i) => i >= 0 && i <= 255
        case _ => true)
    val valid = groups.forall(g =>
      g.sparklines.nonEmpty && g.lineWeight.isFinite && g.lineWeight >= 0 && g.lineWeight <= 1584 &&
        finite(g.minimum) && finite(g.maximum) && g.colors.values.forall(validColor) &&
        g.dates.forall(_.trim.nonEmpty) && g.sparklines.forall(_.source.forall(_.trim.nonEmpty))
    ) &&
      locations.distinct.size == locations.size
    Either.cond(
      valid,
      (),
      com.tjclp.xl.error.XLError
        .InvalidArgument("sparkline groups", "invalid group properties or duplicate locations")
    )

  private def qualifier(text: String): Option[(String, String, String)] =
    val mark =
      if text.endsWith("#REF!") then text.lastIndexOf('!', text.length - 2)
      else text.lastIndexOf('!')
    Option.when(mark >= 0) {
      val prefix = text.take(mark)
      val name =
        if prefix.startsWith("'") && prefix.endsWith("'") then
          prefix.drop(1).dropRight(1).replace("''", "'")
        else prefix
      (name, text.take(mark + 1), text.drop(mark + 1))
    }

  private[xl] def rename(
    groups: Vector[SparklineGroup],
    renamed: Map[String, SheetName]
  ): Vector[SparklineGroup] =
    def update(s: String) = qualifier(s)
      .flatMap { (name, _, ref) =>
        renamed
          .get(name.toLowerCase(java.util.Locale.ROOT))
          .map(n => SheetName.quoteForFormula(n.value) + "!" + ref)
      }
      .getOrElse(s)
    if renamed.isEmpty then groups
    else
      groups.map(g =>
        g.copy(
          dates = g.dates.map(update),
          sparklines = g.sparklines.map(s => s.copy(source = s.source.map(update)))
        )
      )

  private[xl] def shift(
    groups: Vector[SparklineGroup],
    owner: SheetName,
    edited: String,
    rowAxis: Boolean,
    at: Int,
    count: Int,
    deleting: Boolean,
    moveLocations: Boolean
  ): Vector[SparklineGroup] =
    if groups.isEmpty || count <= 0 then groups
    else
      def index(r: ARef) = if rowAxis then r.row.index0 else r.col.index0
      def rebuild(r: ARef, i: Int) =
        if rowAxis then ARef.from0(r.col.index0, i) else ARef.from0(i, r.row.index0)
      def span(a: ARef, b: ARef) = com.tjclp.xl.sheets.Sheet.shiftSpan(
        index(a),
        index(b),
        at,
        count,
        deleting,
        if rowAxis then Row.MaxIndex0 else Column.MaxIndex0
      )
      def ref(raw: String): Option[(ARef, Anchor)] =
        val (clean, anchor) = Anchor.parse(raw)
        ARef.parse(clean).toOption.map(_ -> anchor)
      def point(r: ARef, a: Anchor): String =
        (if a.isColAbsolute then "$" else "") + r.col.toLetter + (if a.isRowAbsolute then "$"
                                                                  else "") + r.row.index1.toString
      def rewrite(text: String): String =
        val (sheet, prefix, body) = qualifier(text).getOrElse((owner.value, "", text))
        if !sheet.equalsIgnoreCase(edited) then text
        else
          body.split(":", -1).toList match
            case a :: Nil =>
              ref(a).fold(text) { (r, anchor) =>
                prefix + span(r, r).fold("#REF!")((i, _) => point(rebuild(r, i), anchor))
              }
            case a :: b :: Nil =>
              (ref(a), ref(b)) match
                case (Some((ra, aa)), Some((rb, ab))) =>
                  prefix + span(ra, rb).fold("#REF!")((i, j) =>
                    point(rebuild(ra, i), aa) + ":" + point(rebuild(rb, j), ab)
                  )
                case _ => text
            case _ => text
      groups.flatMap { group =>
        val lines = group.sparklines.flatMap { s =>
          val location =
            if moveLocations then span(s.location, s.location).map((i, _) => rebuild(s.location, i))
            else Some(s.location)
          location.map(r => s.copy(location = r, source = s.source.map(rewrite)))
        }
        Option.when(lines.nonEmpty)(
          group.copy(sparklines = lines, dates = group.dates.map(rewrite))
        )
      }
