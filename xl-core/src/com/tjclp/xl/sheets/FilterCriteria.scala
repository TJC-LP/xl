package com.tjclp.xl.sheets

/** Excel worksheet auto-filter criterion for one column relative to the filter range. */
final case class FilterColumn(
  colId: Int,
  criterion: FilterCriteria,
  hiddenButton: Boolean = false,
  showButton: Boolean = true
) derives CanEqual

enum FilterCriteria derives CanEqual:
  case All
  case Values(
    values: Vector[String],
    includeBlank: Boolean = false,
    dates: Vector[FilterDateGroup] = Vector.empty
  )
  case Custom(predicates: Vector[CustomFilter], and: Boolean = false)
  case Top10(
    value: BigDecimal,
    top: Boolean = true,
    percent: Boolean = false,
    appliedValue: Option[BigDecimal] = None
  )
  case Dynamic(
    kind: DynamicFilterKind,
    value: Option[BigDecimal] = None,
    maxValue: Option[BigDecimal] = None
  )

  /** DXF index in the workbook's differential-format table. */
  case ColorFilter(
    dxfId: Int,
    cellColor: Boolean = true,
    differential: Option[com.tjclp.xl.styles.Dxf] = None
  )
  case IconFilter(set: FilterIconSet, iconId: Int)

  /** The Office 2010 predicate and the older Excel predicate provided by the same source column. */
  case Alternate(primary: FilterCriteria, fallback: Option[FilterCriteria.Custom])

object FilterCriteria:
  /**
   * These values have a published Office 2010 representation; the ordinary filter codes have
   * narrower domains.
   */
  private[xl] def requiresOffice2010(criterion: FilterCriteria): Boolean = criterion match
    case Values(values, _, _) => values.exists(_.length > 255)
    case Custom(fs, _) =>
      fs.exists(_.value match
        case FilterOperand.Text(value) => value.length > 255
        case _ => false)
    case IconFilter(icon, _) =>
      icon == FilterIconSet.ThreeStars || icon == FilterIconSet.ThreeTriangles || icon == FilterIconSet.FiveBoxes
    case _ => false

enum FilterDatePart derives CanEqual:
  case Year, Month, Day, Hour, Minute, Second

final case class FilterDateGroup(
  by: FilterDatePart,
  year: Int,
  month: Int = 1,
  day: Int = 1,
  hour: Int = 0,
  minute: Int = 0,
  second: Int = 0
) derives CanEqual

enum FilterCompareOp derives CanEqual:
  case LessThan, Equal, LessThanOrEqual, GreaterThan, NotEqual, GreaterThanOrEqual

enum FilterOperand derives CanEqual:
  case Text(value: String)
  case Number(value: BigDecimal)
  case Bool(value: Boolean)
  case Blanks, NonBlanks

final case class CustomFilter(operator: FilterCompareOp, value: FilterOperand) derives CanEqual

enum DynamicFilterKind derives CanEqual:
  case NullFilter, AboveAverage, BelowAverage, Tomorrow, Today, Yesterday, NextWeek, ThisWeek,
    LastWeek, NextMonth, ThisMonth, LastMonth, NextQuarter, ThisQuarter, LastQuarter, NextYear,
    ThisYear, LastYear, YearToDate, Q1, Q2, Q3, Q4, M1, M2, M3, M4, M5, M6, M7, M8, M9, M10, M11,
    M12

  def xmlToken: String = this match
    case NullFilter => "null"
    case k if k.ordinal >= Q1.ordinal => k.toString
    case k => k.toString.headOption.fold("")(c => c.toLower.toString + k.toString.drop(1))

enum FilterIconSet(val xmlToken: String) derives CanEqual:
  case ThreeArrows extends FilterIconSet("3Arrows")
  case ThreeArrowsGray extends FilterIconSet("3ArrowsGray")
  case ThreeFlags extends FilterIconSet("3Flags")
  case ThreeTrafficLights1 extends FilterIconSet("3TrafficLights1")
  case ThreeTrafficLights2 extends FilterIconSet("3TrafficLights2")
  case ThreeSigns extends FilterIconSet("3Signs")
  case ThreeSymbols extends FilterIconSet("3Symbols")
  case ThreeSymbols2 extends FilterIconSet("3Symbols2")
  case FourArrows extends FilterIconSet("4Arrows")
  case FourArrowsGray extends FilterIconSet("4ArrowsGray")
  case FourRedToBlack extends FilterIconSet("4RedToBlack")
  case FourRating extends FilterIconSet("4Rating")
  case FourTrafficLights extends FilterIconSet("4TrafficLights")
  case FiveArrows extends FilterIconSet("5Arrows")
  case FiveArrowsGray extends FilterIconSet("5ArrowsGray")
  case FiveRating extends FilterIconSet("5Rating")
  case FiveQuarters extends FilterIconSet("5Quarters")
  case ThreeStars extends FilterIconSet("3Stars")
  case ThreeTriangles extends FilterIconSet("3Triangles")
  case FiveBoxes extends FilterIconSet("5Boxes")
  case NoIcons extends FilterIconSet("NoIcons")
