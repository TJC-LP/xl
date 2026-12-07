package com.tjclp.xl.styles.numfmt

/**
 * Number format codes for Excel cell values.
 *
 * Includes built-in formats and custom format strings.
 */

/** Number format for cell values */
enum NumFmt:
  case General
  case Integer // 0
  case Decimal // 0.00
  case ThousandsSeparator // #,##0
  case ThousandsDecimal // #,##0.00
  case Currency // $#,##0.00
  case Percent // 0%
  case PercentDecimal // 0.00%
  case Scientific // 0.00E+00
  case Fraction // # ?/?
  case Date // m/d/yy
  case DateTime // m/d/yy h:mm
  case Time // h:mm:ss
  case Text // @
  case Custom(code: String) // User-defined format

object NumFmt:
  private val builtInById: Map[Int, NumFmt] = Map(
    0 -> General,
    1 -> Integer,
    2 -> Decimal,
    3 -> ThousandsSeparator,
    4 -> ThousandsDecimal,
    5 -> Currency,
    6 -> Currency,
    7 -> Currency,
    8 -> Currency,
    9 -> Percent,
    10 -> PercentDecimal,
    11 -> Scientific,
    12 -> Fraction,
    13 -> Fraction,
    14 -> Date,
    15 -> Date,
    16 -> Date,
    17 -> Date,
    18 -> Time,
    19 -> Time,
    20 -> Time,
    21 -> Time,
    22 -> DateTime,
    // IDs 23-48: Additional built-in formats (ECMA-376 Part 1, §18.8.30)
    23 -> Custom("General"),
    27 -> Custom("[$-404]e/m/d"),
    28 -> Custom("[$-404]e\"年\"m\"月\"d\"日\""),
    29 -> Custom("[$-404]e\"年\"m\"月\"d\"日\""),
    30 -> Custom("m/d/yy"),
    31 -> Custom("yyyy\"年\"m\"月\"d\"日\""),
    32 -> Custom("h\"時\"mm\"分\""),
    33 -> Custom("h\"時\"mm\"分\"ss\"秒\""),
    34 -> Custom("yyyy\"年\"m\"月\""),
    35 -> Custom("m\"月\"d\"日\""),
    36 -> Custom("[$-404]e/m/d"),
    37 -> Custom("#,##0 ;(#,##0)"),
    38 -> Custom("#,##0 ;[Red](#,##0)"),
    // CRITICAL: Accounting formats (fix for the bug)
    39 -> Custom("#,##0.00;(#,##0.00)"),
    40 -> Custom("#,##0.00;[Red](#,##0.00)"),
    41 -> Custom("_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)"),
    42 -> Custom("_(\"$\"* #,##0_);_(\"$\"* (#,##0);_(\"$\"* \"-\"_);_(@_)"),
    43 -> Custom("_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)"),
    44 -> Custom("_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)"),
    45 -> Custom("mm:ss"),
    46 -> Custom("[h]:mm:ss"),
    47 -> Custom("mmss.0"),
    48 -> Custom("##0.0E+0"),
    49 -> Text
  )

  /** Built-in format ID mapping for OOXML */
  def builtInId(fmt: NumFmt): Option[Int] = fmt match
    case General => Some(0)
    case Integer => Some(1)
    case Decimal => Some(2)
    case ThousandsSeparator => Some(3)
    case ThousandsDecimal => Some(4)
    case Percent => Some(9)
    case PercentDecimal => Some(10)
    case Scientific => Some(11)
    case Fraction => Some(12)
    case Currency => Some(7) // Simplified; actual format varies by locale
    case Date => Some(14)
    case Time => Some(21)
    case DateTime => Some(22)
    case Text => Some(49)
    case Custom(_) => None

  /**
   * First numFmtId available for custom format declarations. Ids 0-163 are reserved for built-in
   * formats (ECMA-376 Part 1, §18.8.30); `<numFmt>` declarations Excel writes start here.
   */
  val FirstCustomId: Int = 164

  /**
   * A source format ID is reusable only when its declaration (or implicit built-in meaning) matches
   * the actual requested format. Unrecognized reserved IDs retain their General projection.
   */
  private[xl] def existingId(
    requested: Option[Int],
    fmt: NumFmt,
    declarations: Map[Int, NumFmt]
  ): Option[Int] =
    requested.filter(i =>
      declarations
        .get(i)
        .fold(i >= 0 && i < FirstCustomId && fromId(i).getOrElse(General) == fmt)(_ == fmt)
    )

  /**
   * The canonical format-code string for a format — a TOTAL inverse of [[parse]] (GH-404).
   *
   * `parse(formatCode(fmt)) == fmt` for every case except Currency, whose code "$#,##0.00" parses
   * back as Custom ([[parse]] cannot claim it without shadowing genuine custom declarations). Every
   * emitter that writes a formatCode attribute must use this; a partial mapping with an "unknown →
   * General" fallback is what silently un-formatted cells in GH-404.
   */
  def formatCode(fmt: NumFmt): String = fmt match
    case General => "General"
    case Integer => "0"
    case Decimal => "0.00"
    case ThousandsSeparator => "#,##0"
    case ThousandsDecimal => "#,##0.00"
    case Currency => "$#,##0.00" // NB: parses back as Custom — documented one-way case
    case Percent => "0%"
    case PercentDecimal => "0.00%"
    case Scientific => "0.00E+00"
    case Fraction => "# ?/?"
    case Date => "m/d/yy"
    case DateTime => "m/d/yy h:mm"
    case Time => "h:mm:ss"
    case Text => "@"
    case Custom(code) => code

  /** Parse format code to NumFmt */
  def parse(code: String): NumFmt = code match
    case "General" => General
    case "0" => Integer
    case "0.00" => Decimal
    case "#,##0" => ThousandsSeparator
    case "#,##0.00" => ThousandsDecimal
    case "0%" => Percent
    case "0.00%" => PercentDecimal
    case "0.00E+00" => Scientific
    case "# ?/?" => Fraction
    case "m/d/yy" => Date
    case "m/d/yy h:mm" => DateTime
    case "h:mm:ss" => Time
    case "@" => Text
    case other => Custom(other)

  /** Resolve number format by built-in ID (optionally using an explicit format code). */
  def fromId(id: Int, formatCode: Option[String] = None): Option[NumFmt] =
    builtInById.get(id).orElse(formatCode.map(parse))
