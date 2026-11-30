package com.tjclp.xl.formula.functions

import java.util.Locale

import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * #982: what CELL("format"), CELL("color") and CELL("parentheses") report for a cell's number
 * format, as Excel (en-US) computes it from the format code. Every rule below was read off Excel
 * 16.115 for Mac recalculating made-up books (CellFormatInfoSpec holds the observed table):
 *
 *   - Only the first section decides the code. `General`, fractions, text (`@`) and a section with
 *     no digit placeholder are `G`.
 *   - Numbers: scientific `S`, else percent `P`, else currency `C`, else thousands-separated `,`,
 *     else fixed `F`, followed by the number of decimal places. Currency is the quoted `"$"` Excel
 *     writes for its own Currency and Accounting formats; a bare `$`, `\$`, `[$$-409]` or another
 *     symbol is a literal, so `$#,##0.00` is `,2`.
 *   - Dates and times: the order of the first date/time parts decides (day, month, year, hour,
 *     minute). d-m-y is `D1`, d-m `D2`, m-y `D3`, m-d-y `D4`, m-d `D5`; h:mm with seconds and AM/PM
 *     is `D6`, AM/PM `D7`, seconds `D8`, neither `D9`; anything else (`yyyy-mm-dd`, `mmm`,
 *     `[h]:mm:ss`, `mm:ss`) is `G`. A `[$…]` locale tag counts as a leading day part, so
 *     `[$-409]m/d/yy` is `D2` and `[$-409]d-mmm-yy` is `G`, as Excel reports them.
 *   - `-` follows when the format has a negative section and one of its first two sections is
 *     coloured; `()` when the first section has an unquoted `(`, escaped or not (`_(` padding does
 *     not count). CELL("color") and CELL("parentheses") are those two flags as 1 or 0.
 */
private[functions] object CellFormatInfo:

  /** The CELL("format") code, the colour flag and the parentheses flag of one number format. */
  final case class Info(code: String, colored: Boolean, parenthesized: Boolean):
    def formatText: String =
      code + (if colored then "-" else "") + (if parenthesized then "()" else "")

  /**
   * The format code Excel shows for a cell style: the en-US code of its built-in format id when it
   * has one (several ids share one NumFmt case, so the id decides), else xl's code for the format.
   * xl writes its named formats under their built-in ids, so a named format reads the same way.
   */
  def formatCode(style: CellStyle): String =
    style.numFmtId
      .orElse(NumFmt.builtInId(style.numFmt))
      .flatMap(BuiltInCodes.get)
      .getOrElse(NumFmt.formatCode(style.numFmt))

  def of(style: CellStyle): Info = classify(formatCode(style))

  // Excel's en-US codes for the built-in ids whose meaning NumFmt does not keep (ECMA-376
  // §18.8.30 lists them; Excel writes the currency ones with a quoted "$")
  private val BuiltInCodes: Map[Int, String] = Map(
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

  // ===== Tokens of a format code =====

  private enum Token derives CanEqual:
    case Literal(c: Char) // an unquoted character
    case Escaped(c: Char) // `\c`
    case Quoted(text: String) // `"text"`
    case Bracket(text: String) // `[text]`: colour, locale tag, elapsed time or condition
    case Skip // `_c` padding or `*c` fill

  /** The code's sections (split at unquoted `;`), each as tokens. */
  private def sections(code: String): Vector[Vector[Token]] =
    @annotation.tailrec
    def loop(
      i: Int,
      current: Vector[Token],
      done: Vector[Vector[Token]]
    ): Vector[Vector[Token]] =
      if i >= code.length then done :+ current
      else
        code.charAt(i) match
          case ';' => loop(i + 1, Vector.empty, done :+ current)
          case '\\' if i + 1 < code.length =>
            loop(i + 2, current :+ Token.Escaped(code.charAt(i + 1)), done)
          case '_' | '*' if i + 1 < code.length => loop(i + 2, current :+ Token.Skip, done)
          case '"' =>
            val end = code.indexOf('"', i + 1)
            val stop = if end < 0 then code.length else end
            loop(stop + 1, current :+ Token.Quoted(code.substring(i + 1, stop)), done)
          case '[' =>
            val end = code.indexOf(']', i + 1)
            val stop = if end < 0 then code.length else end
            loop(stop + 1, current :+ Token.Bracket(code.substring(i + 1, stop)), done)
          case c => loop(i + 1, current :+ Token.Literal(c), done)
    loop(0, Vector.empty, Vector.empty)

  private val ColorNames =
    Set("black", "blue", "cyan", "green", "magenta", "red", "white", "yellow")

  private def isColor(token: Token): Boolean = token match
    case Token.Bracket(text) =>
      val lower = text.toLowerCase(Locale.ROOT)
      ColorNames.contains(lower) ||
      (lower.startsWith("color") && lower.length > 5 && lower.drop(5).forall(_.isDigit))
    case _ => false

  private def literals(section: Vector[Token]): String =
    section.collect { case Token.Literal(c) => c }.mkString

  // ===== Classification =====

  def classify(code: String): Info =
    val parts = sections(code)
    val first = parts.headOption.getOrElse(Vector.empty)
    val colored = parts.sizeIs >= 2 && parts.take(2).exists(_.exists(isColor))
    val parenthesized = first.exists {
      case Token.Literal('(') | Token.Escaped('(') => true
      case _ => false
    }
    Info(sectionCode(first), colored, parenthesized)

  private def sectionCode(section: Vector[Token]): String =
    val text = literals(section).toLowerCase(Locale.ROOT)
    if text.contains("general") then "G"
    else
      dateParts(section) match
        case Some(parts) => dateCode(parts)
        case None => numberCode(section)

  /** Excel's date/time parts. */
  private enum Part derives CanEqual:
    case Day, Month, Year, Hour, Minute, Second, Other

  private final case class DateParts(order: Vector[Part], amPm: Boolean)

  /**
   * The section's date and time parts in order, or None for a number format. `m` is a minute when
   * it follows an hour or precedes a second, as Excel reads it.
   */
  private def dateParts(section: Vector[Token]): Option[DateParts] =
    // (part letter or bracket marker, from a literal run)
    val runs: Vector[Char] = section.flatMap {
      case Token.Literal(c) => Vector(c.toLower)
      case Token.Bracket(text) if text.startsWith("$") => Vector('L') // locale tag
      case Token.Bracket(text) if isElapsed(text) => Vector('X')
      case _ => Vector(' ')
    }
    val joined = runs.mkString
    val amPm = joined.contains("am/pm") || joined.contains("a/p")
    val cleaned = joined.replace("am/pm", " ").replace("a/p", " ")
    val letters = cleaned.foldLeft(Vector.empty[Char]) { (acc, c) =>
      if "ymdhsLX".contains(c) && !acc.lastOption.contains(c) then acc :+ c
      else if "ymdhsLX".contains(c) then acc
      else acc :+ ' '
    }
    val raw = letters.filter(_ != ' ')
    if !raw.exists("ymdhs".contains(_)) then None
    else
      val parts = raw.indices.toVector.map { i =>
        raw(i) match
          case 'y' => Part.Year
          case 'd' | 'L' => Part.Day
          case 'h' => Part.Hour
          case 's' => Part.Second
          case 'm' =>
            val afterHour = i > 0 && raw(i - 1) == 'h'
            val beforeSecond = i + 1 < raw.length && raw(i + 1) == 's'
            if afterHour || beforeSecond then Part.Minute else Part.Month
          case _ => Part.Other
      }
      Some(DateParts(parts, amPm))

  private def isElapsed(text: String): Boolean =
    val lower = text.toLowerCase(Locale.ROOT)
    lower.nonEmpty && (lower.forall(_ == 'h') || lower.forall(_ == 'm') || lower.forall(_ == 's'))

  private def dateCode(parts: DateParts): String =
    parts.order match
      case Part.Day +: Part.Month +: Part.Year +: _ => "D1"
      case Part.Day +: Part.Month +: _ => "D2"
      case Part.Month +: Part.Year +: _ => "D3"
      case Part.Month +: Part.Day +: Part.Year +: _ => "D4"
      case Part.Month +: Part.Day +: _ => "D5"
      case Part.Hour +: Part.Minute +: rest =>
        val seconds = rest.contains(Part.Second)
        if seconds && parts.amPm then "D6"
        else if parts.amPm then "D7"
        else if seconds then "D8"
        else "D9"
      case _ => "G"

  private def isPlaceholder(c: Char): Boolean = c == '0' || c == '#' || c == '?'

  private def numberCode(section: Vector[Token]): String =
    val chars = literals(section)
    if !chars.exists(isPlaceholder) || chars.contains('/') then "G"
    else
      val exponent = chars.indexWhere(c => c == 'E' || c == 'e')
      val scientific = exponent >= 0 && exponent + 1 < chars.length &&
        (chars.charAt(exponent + 1) == '+' || chars.charAt(exponent + 1) == '-')
      val mantissa = if exponent >= 0 then chars.take(exponent) else chars
      val point = mantissa.indexOf('.')
      val decimals = if point < 0 then 0 else mantissa.drop(point + 1).count(isPlaceholder)
      val integer = if point < 0 then mantissa else mantissa.take(point)
      val thousands = integer.indices.exists { i =>
        integer.charAt(i) == ',' && i > 0 && i + 1 < integer.length &&
        isPlaceholder(integer.charAt(i - 1)) && isPlaceholder(integer.charAt(i + 1))
      }
      val kind =
        if scientific then "S"
        else if chars.contains('%') then "P"
        else if section.contains(Token.Quoted("$")) then "C"
        else if thousands then ","
        else "F"
      s"$kind$decimals"
