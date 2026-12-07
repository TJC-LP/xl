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
  /**
   * Excel's en-US format codes for the built-in number format ids (ECMA-376 Part 1, §18.8.30 lists
   * them; Excel writes the currency ones with a quoted `"$"`). A cell whose style names one of
   * these ids carries no `<numFmt>` declaration, so this table is the only place its code lives.
   */
  val excelBuiltInCodes: Map[Int, String] = Map(
    0 -> "General",
    1 -> "0",
    2 -> "0.00",
    3 -> "#,##0",
    4 -> "#,##0.00",
    5 -> "\"$\"#,##0_);\\(\"$\"#,##0\\)",
    6 -> "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)",
    7 -> "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)",
    8 -> "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
    9 -> "0%",
    10 -> "0.00%",
    11 -> "0.00E+00",
    12 -> "# ?/?",
    13 -> "# ??/??",
    14 -> "m/d/yyyy",
    15 -> "d-mmm-yy",
    16 -> "d-mmm",
    17 -> "mmm-yy",
    18 -> "h:mm AM/PM",
    19 -> "h:mm:ss AM/PM",
    20 -> "h:mm",
    21 -> "h:mm:ss",
    22 -> "m/d/yyyy h:mm",
    37 -> "#,##0_);(#,##0)",
    38 -> "#,##0_);[Red](#,##0)",
    39 -> "#,##0.00_);(#,##0.00)",
    40 -> "#,##0.00_);[Red](#,##0.00)",
    41 -> "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
    42 -> "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
    43 -> "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
    44 -> "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
    45 -> "mm:ss",
    46 -> "[h]:mm:ss",
    47 -> "mmss.0",
    48 -> "##0.0E+0",
    49 -> "@"
  )

  /**
   * GH-995: built-in ids no named case means, read as their Excel code so a cell styled by id alone
   * displays as Excel shows it: the whole-dollar and red-negative currencies (5, 6, 8), the
   * two-digit fraction (13) and the date/time variants (15-20). They were folded into `Currency`,
   * `Fraction`, `Date` and `Time`, losing the decimals, the colour and the field order. The ids xl
   * itself writes for its named cases (7, 14, 21, 22) keep reading as those cases, so a book xl
   * wrote round-trips to the same model.
   */
  private val codeOnlyBuiltInIds: Set[Int] = Set(5, 6, 8, 13, 15, 16, 17, 18, 19, 20)

  /**
   * Built-in ids Excel resolves in the reader's locale when no `<numFmt>` declares them: the
   * currency and accounting ids 5-8 and 41-44 and the short dates 14 and 22. A file that declares
   * one of these ids pins its code (`"$"`), so the declaration must survive a write (GH-995).
   */
  def isLocaleDependentId(id: Int): Boolean = localeDependentIds.contains(id)

  private val localeDependentIds: Set[Int] = Set(5, 6, 7, 8, 14, 22, 41, 42, 43, 44)

  /**
   * True when `code` is the built-in code of `id`, so a style can name the id instead of declaring
   * a custom `<numFmt>` (GH-995).
   */
  def isBuiltInCode(id: Int, code: String): Boolean =
    id < FirstCustomId && excelBuiltInCodes.get(id).contains(code)

  private val builtInById: Map[Int, NumFmt] = codeOnlyBuiltInIds.iterator
    .flatMap(id => excelBuiltInCodes.get(id).map(code => id -> (Custom(code): NumFmt)))
    .toMap ++ Map(
    0 -> General,
    1 -> Integer,
    2 -> Decimal,
    3 -> ThousandsSeparator,
    4 -> ThousandsDecimal,
    7 -> Currency,
    9 -> Percent,
    10 -> PercentDecimal,
    11 -> Scientific,
    12 -> Fraction,
    14 -> Date,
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
