package com.tjclp.xl.ooxml

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}

/**
 * OOXML shared-formula support shared by the DOM and streaming readers.
 *
 * A shared-formula dependent stores only a group index; its formula is the master's expression
 * copied from the master cell to the dependent cell. Copying is anchor-aware, so this translator
 * rewrites A1 references without requiring the evaluator's deliberately smaller formula grammar. In
 * particular, unsupported Excel functions and syntax remain opaque while references still move.
 */
private[xl] object SharedFormula:

  type Index = Long

  private val MaxUnsignedInt = 4_294_967_295L

  /** Normalize the xsd:unsignedInt lexical space used by `<f si="...">`. */
  def parseIndex(raw: String): Option[Index] =
    raw.trim.toLongOption.filter(index => index >= 0L && index <= MaxUnsignedInt)

  final case class Master(
    origin: ARef,
    expression: String,
    range: Option[CellRange] = None
  )

  /** Expand `master` for `target`, following Excel fill/copy reference semantics. */
  def translate(master: Master, target: ARef): String =
    val colDelta = target.col.index0 - master.origin.col.index0
    val rowDelta = target.row.index0 - master.origin.row.index0
    if colDelta == 0 && rowDelta == 0 then master.expression
    else translateExpression(master.expression, colDelta, rowDelta)

  private final case class ColPart(index0: Int, absolute: Boolean, end: Int)
  private final case class RowPart(index0: Int, absolute: Boolean, end: Int)
  private final case class CellPart(
    colIndex0: Int,
    rowIndex0: Int,
    colAbsolute: Boolean,
    rowAbsolute: Boolean,
    end: Int
  )

  /**
   * Lexically translate references while leaving strings, quoted sheet/workbook names, and
   * structured-reference brackets untouched. This intentionally does not parse the whole formula:
   * shared formulas may contain any function Excel supports, not just xl-evaluator's typed subset.
   * Structured-reference payloads stay deliberately opaque: horizontal table-column translation
   * requires table schema/context that this low-level OOXML reader does not have.
   */
  private def translateExpression(expression: String, colDelta: Int, rowDelta: Int): String =
    rewriteReferences(expression) {
      case Reference.Cells(start, end, _) => renderCellRange(start, end, colDelta, rowDelta)
      case Reference.Columns(start, end, _) => renderColumnRange(start, end, colDelta)
      case Reference.Rows(start, end, _) => renderRowRange(start, end, rowDelta)
      case Reference.Cell(cell, _) => renderCell(cell, colDelta, rowDelta)
    }

  /**
   * #865: `expression` with every A1 reference respelled in R1C1 notation relative to `origin` —
   * `B2*C2` at D2 becomes `RC[-2]*RC[-1]`, `$A$1` becomes `R1C1`. Two cells whose keys are equal
   * hold "the same formula" in Excel's sense (a fill-drag of one gives the other), which is what
   * Excel's inconsistent-formula error check compares. Function and defined names are folded to
   * upper case (Excel stores `=sum(A1)` as `=SUM(A1)`; xl keeps what was typed); strings, quoted
   * names and structured references stay as written, exactly as [[translate]] leaves them.
   */
  def r1c1Key(expression: String, origin: ARef): String =
    def col(index0: Int, absolute: Boolean): String =
      if absolute then s"C${index0 + 1}" else relative('C', index0 - origin.col.index0)
    def row(index0: Int, absolute: Boolean): String =
      if absolute then s"R${index0 + 1}" else relative('R', index0 - origin.row.index0)
    def cell(c: CellPart): String =
      row(c.rowIndex0, c.rowAbsolute) + col(c.colIndex0, c.colAbsolute)
    rewriteReferences(expression, foldCase = true) {
      case Reference.Cells(start, end, _) => s"${cell(start)}:${cell(end)}"
      case Reference.Columns(start, end, _) =>
        s"${col(start.index0, start.absolute)}:${col(end.index0, end.absolute)}"
      case Reference.Rows(start, end, _) =>
        s"${row(start.index0, start.absolute)}:${row(end.index0, end.absolute)}"
      case Reference.Cell(c, _) => cell(c)
    }

  private def relative(axis: Char, delta: Int): String =
    if delta == 0 then axis.toString else s"$axis[$delta]"

  /**
   * The sheet qualifier ending just before `index` (`Model!` or `'My Model'!`), if any: `Some("")`
   * when it is not a single local sheet (a 3-D span or an external `[1]` / `[Book.xlsx]` prefix).
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def qualifierBefore(input: String, index: Int): Option[String] =
    if index == 0 || input.charAt(index - 1) != '!' then None
    else
      val bang = index - 1
      if bang > 0 && input.charAt(bang - 1) == '\'' then
        // walk back to the opening quote, stepping over doubled quotes inside the name
        var j = bang - 2
        var open = -1
        while j >= 0 && open < 0 do
          if input.charAt(j) == '\'' then
            if j > 0 && input.charAt(j - 1) == '\'' then j -= 2 else open = j
          else j -= 1
        if open < 0 then Some("")
        else
          val name = input.substring(open + 1, bang - 1).replace("''", "'")
          Some(if name.startsWith("[") || name.contains(":") then "" else name)
      else
        var start = bang
        while start > 0 && isNameChar(input.charAt(start - 1)) do start -= 1
        val foreign =
          start > 0 && (input.charAt(start - 1) == ']' || input.charAt(start - 1) == ':')
        Some(if foreign || start == bang then "" else input.substring(start, bang))

  /**
   * #865: every reference `expression` makes to the sheet `own` — unqualified, or qualified with
   * that sheet's own name (`Model!B3:B5`, `'My Model'!B3:B5`, matched ignoring case as Excel
   * resolves it) — as ranges in the order written: a single cell is a one-cell range, `A:A` and
   * `1:2` span the whole column or row. References to another sheet, across sheets (`S1:S2!A1:A2`)
   * or into another workbook (`[1]S!A1:A2`) are not listed. Read lexically, like [[translate]], so
   * it works on any formula Excel can store.
   */
  def localReferences(expression: String, own: String): Vector[CellRange] =
    val found = Vector.newBuilder[CellRange]
    def local(qualifier: Option[String]): Boolean = qualifier.forall(_.equalsIgnoreCase(own))
    def at(c: CellPart): ARef = ARef.from0(c.colIndex0, c.rowIndex0)
    rewriteReferences(expression) { reference =>
      reference match
        case Reference.Cells(start, end, q) if local(q) => found += CellRange(at(start), at(end))
        case Reference.Cell(c, q) if local(q) => found += CellRange(at(c), at(c))
        case Reference.Columns(start, end, q) if local(q) =>
          found += CellRange(ARef.from0(start.index0, 0), ARef.from0(end.index0, Row.MaxIndex0))
        case Reference.Rows(start, end, q) if local(q) =>
          found += CellRange(ARef.from0(0, start.index0), ARef.from0(Column.MaxIndex0, end.index0))
        case _ => ()
      ""
    }
    found.result()

  /**
   * One A1 reference token the lexer found, with its `Sheet!` qualifier: `None` when unqualified,
   * `Some(name)` for one plain sheet (quotes removed), `Some("")` for a qualifier that is not one
   * sheet of this workbook (3-D, external) — never equal to a sheet's name.
   */
  private enum Reference:
    case Cells(start: CellPart, end: CellPart, qualifier: Option[String])
    case Columns(start: ColPart, end: ColPart, qualifier: Option[String])
    case Rows(start: RowPart, end: RowPart, qualifier: Option[String])
    case Cell(cell: CellPart, qualifier: Option[String])

  /**
   * The one reference lexer: `expression` with each reference token replaced by `render(token)`,
   * everything else copied.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def rewriteReferences(expression: String, foldCase: Boolean = false)(
    render: Reference => String
  ): String =
    val out = new StringBuilder(expression.length + 16)
    var index = 0
    var bracketDepth = 0

    while index < expression.length do
      val ch = expression.charAt(index)

      if bracketDepth > 0 then
        out.append(ch)
        if ch == '[' then bracketDepth += 1
        else if ch == ']' then bracketDepth -= 1
        index += 1
      else
        ch match
          case '"' =>
            val end = quotedEnd(expression, index, '"')
            out.append(expression.substring(index, end))
            index = end

          case '\'' =>
            // Single quotes delimit sheet/workbook qualifiers. A doubled quote escapes a quote in
            // the name, just as doubled double-quotes do in string literals.
            val end = quotedEnd(expression, index, '\'')
            out.append(expression.substring(index, end))
            index = end

          case '[' =>
            // Covers both external-workbook qualifiers ([Book.xlsx]) and structured references.
            // Neither may have its contents translated as ordinary A1 references.
            out.append(ch)
            bracketDepth = 1
            index += 1

          case _ =>
            val replacement =
              parseCellRange(expression, index)
                .map { case (start, end) =>
                  (end.end, render(Reference.Cells(start, end, qualifierBefore(expression, index))))
                }
                .orElse {
                  parseColumnRange(expression, index).map { case (start, end) =>
                    (
                      end.end,
                      render(Reference.Columns(start, end, qualifierBefore(expression, index)))
                    )
                  }
                }
                .orElse {
                  parseRowRange(expression, index).map { case (start, end) =>
                    (
                      end.end,
                      render(Reference.Rows(start, end, qualifierBefore(expression, index)))
                    )
                  }
                }
                .orElse {
                  // Avoid rescanning every suffix of a long defined name. Once the first
                  // character has failed to form a reference, every later character in that
                  // name has a non-boundary predecessor and can be rejected in O(1).
                  if !hasBoundaryBefore(expression, index) then None
                  else
                    parseCellPart(expression, index)
                      .filter(cell => hasBoundaryAfter(expression, cell.end))
                      .map { cell =>
                        val original = expression.substring(index, cell.end)
                        val rendered =
                          if isNonReferenceUse(expression, cell.end) then
                            if foldCase then original.toUpperCase(java.util.Locale.ROOT)
                            else original
                          else render(Reference.Cell(cell, qualifierBefore(expression, index)))
                        (cell.end, rendered)
                      }
                }

            replacement match
              case Some((end, text)) =>
                out.append(text)
                index = end
              case None =>
                out.append(if foldCase then ch.toUpper else ch)
                index += 1

    out.result()

  /** End (exclusive) of a quoted formula segment, tolerating malformed/unclosed input. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def quotedEnd(input: String, start: Int, quote: Char): Int =
    var index = start + 1
    var closed = false
    while index < input.length && !closed do
      if input.charAt(index) == quote then
        if index + 1 < input.length && input.charAt(index + 1) == quote then index += 2
        else
          index += 1
          closed = true
      else index += 1
    index

  private def parseCellRange(input: String, start: Int): Option[(CellPart, CellPart)] =
    if !hasBoundaryBefore(input, start) then None
    else
      for
        first <- parseCellPart(input, start)
        if first.end < input.length && input.charAt(first.end) == ':'
        second <- parseCellPart(input, first.end + 1)
        if hasBoundaryAfter(input, second.end)
        if !isNonReferenceUse(input, second.end)
      yield (first, second)

  private def parseColumnRange(input: String, start: Int): Option[(ColPart, ColPart)] =
    if !hasBoundaryBefore(input, start) then None
    else
      for
        first <- parseColPart(input, start)
        if first.end < input.length && input.charAt(first.end) == ':'
        second <- parseColPart(input, first.end + 1)
        if hasBoundaryAfter(input, second.end)
        if !isNonReferenceUse(input, second.end)
      yield (first, second)

  private def parseRowRange(input: String, start: Int): Option[(RowPart, RowPart)] =
    if !hasBoundaryBefore(input, start) then None
    else
      for
        first <- parseRowPart(input, start)
        if first.end < input.length && input.charAt(first.end) == ':'
        second <- parseRowPart(input, first.end + 1)
        if hasBoundaryAfter(input, second.end)
        if !isNonReferenceUse(input, second.end)
      yield (first, second)

  private def parseCellPart(input: String, start: Int): Option[CellPart] =
    val colAbsolute = start < input.length && input.charAt(start) == '$'
    val colStart = if colAbsolute then start + 1 else start

    val lettersEnd = spanLetters(input, colStart)
    val letterCount = lettersEnd - colStart
    if letterCount < 1 || letterCount > 3 then None
    else
      val rowAbsolute = lettersEnd < input.length && input.charAt(lettersEnd) == '$'
      val rowStart = if rowAbsolute then lettersEnd + 1 else lettersEnd
      val digitsEnd = spanDigits(input, rowStart)
      if digitsEnd == rowStart then None
      else
        for
          col <- Column.fromLetter(input.substring(colStart, lettersEnd)).toOption
          row1 <- input.substring(rowStart, digitsEnd).toIntOption
          if row1 >= 1 && row1 <= Row.MaxIndex0 + 1
        yield CellPart(col.index0, row1 - 1, colAbsolute, rowAbsolute, digitsEnd)

  private def parseColPart(input: String, start: Int): Option[ColPart] =
    val absolute = start < input.length && input.charAt(start) == '$'
    val lettersStart = if absolute then start + 1 else start
    val end = spanLetters(input, lettersStart)
    val count = end - lettersStart
    if count < 1 || count > 3 then None
    else
      Column
        .fromLetter(input.substring(lettersStart, end))
        .toOption
        .map(col => ColPart(col.index0, absolute, end))

  private def parseRowPart(input: String, start: Int): Option[RowPart] =
    val absolute = start < input.length && input.charAt(start) == '$'
    val digitsStart = if absolute then start + 1 else start
    val end = spanDigits(input, digitsStart)
    if end == digitsStart then None
    else
      input
        .substring(digitsStart, end)
        .toIntOption
        .filter(row1 => row1 >= 1 && row1 <= Row.MaxIndex0 + 1)
        .map(row1 => RowPart(row1 - 1, absolute, end))

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def spanLetters(input: String, start: Int): Int =
    var end = start
    while end < input.length && isAsciiLetter(input.charAt(end)) do end += 1
    end

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def spanDigits(input: String, start: Int): Int =
    var end = start
    while end < input.length && isAsciiDigit(input.charAt(end)) do end += 1
    end

  private def isAsciiLetter(ch: Char): Boolean =
    (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z')

  private def isAsciiDigit(ch: Char): Boolean = ch >= '0' && ch <= '9'

  private def renderCellRange(
    start: CellPart,
    end: CellPart,
    colDelta: Int,
    rowDelta: Int
  ): String =
    (shiftedCell(start, colDelta, rowDelta), shiftedCell(end, colDelta, rowDelta)) match
      case (Some(first), Some(second)) => s"$first:$second"
      case _ => "#REF!"

  private def renderColumnRange(start: ColPart, end: ColPart, colDelta: Int): String =
    (shiftedColumn(start, colDelta), shiftedColumn(end, colDelta)) match
      case (Some(first), Some(second)) => s"$first:$second"
      case _ => "#REF!"

  private def renderRowRange(start: RowPart, end: RowPart, rowDelta: Int): String =
    (shiftedRow(start, rowDelta), shiftedRow(end, rowDelta)) match
      case (Some(first), Some(second)) => s"$first:$second"
      case _ => "#REF!"

  private def renderCell(cell: CellPart, colDelta: Int, rowDelta: Int): String =
    shiftedCell(cell, colDelta, rowDelta).getOrElse("#REF!")

  private def shiftedCell(cell: CellPart, colDelta: Int, rowDelta: Int): Option[String] =
    val col = shiftedIndex(cell.colIndex0, cell.colAbsolute, colDelta, Column.MaxIndex0)
    val row = shiftedIndex(cell.rowIndex0, cell.rowAbsolute, rowDelta, Row.MaxIndex0)
    for
      colIndex <- col
      rowIndex <- row
    yield
      val colAnchor = if cell.colAbsolute then "$" else ""
      val rowAnchor = if cell.rowAbsolute then "$" else ""
      s"$colAnchor${Column.from0(colIndex).toLetter}$rowAnchor${rowIndex + 1}"

  private def shiftedColumn(column: ColPart, delta: Int): Option[String] =
    shiftedIndex(column.index0, column.absolute, delta, Column.MaxIndex0).map { index =>
      val anchor = if column.absolute then "$" else ""
      s"$anchor${Column.from0(index).toLetter}"
    }

  private def shiftedRow(row: RowPart, delta: Int): Option[String] =
    shiftedIndex(row.index0, row.absolute, delta, Row.MaxIndex0).map { index =>
      val anchor = if row.absolute then "$" else ""
      s"$anchor${index + 1}"
    }

  private def shiftedIndex(index: Int, absolute: Boolean, delta: Int, max: Int): Option[Int] =
    val shifted = if absolute then index.toLong else index.toLong + delta.toLong
    Option.when(shifted >= 0L && shifted <= max.toLong)(shifted.toInt)

  private def hasBoundaryBefore(input: String, start: Int): Boolean =
    start == 0 || !isNameChar(input.charAt(start - 1))

  private def hasBoundaryAfter(input: String, end: Int): Boolean =
    end >= input.length || !isNameChar(input.charAt(end))

  private def isNameChar(ch: Char): Boolean =
    ch.isLetterOrDigit || ch == '_' || ch == '.' || ch == '\\' || ch == '?' || ch.toInt > 127

  /**
   * A cell-shaped token is not a reference when it names a function (`LOG10(`), is a short table
   * name before a structured reference (`T1[...]`), or belongs to a sheet/3-D qualifier (`S1!` or
   * `S1:S2!`). Defined names cannot otherwise have the shape of a valid Excel cell reference.
   */
  private def isNonReferenceUse(input: String, end: Int): Boolean =
    nextNonWhitespace(input, end) match
      case Some(('(', _)) | Some(('[', _)) | Some(('!', _)) => true
      case Some((':', colon)) => qualifierBangFollows(input, colon + 1)
      case _ => false

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def nextNonWhitespace(input: String, start: Int): Option[(Char, Int)] =
    var index = start
    while index < input.length && input.charAt(index).isWhitespace do index += 1
    Option.when(index < input.length)((input.charAt(index), index))

  /** True when the remainder of `token:token!` is a 3-D sheet qualifier, not a cell range. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def qualifierBangFollows(input: String, start: Int): Boolean =
    var index = start
    var found = false
    var stopped = false
    while index < input.length && !found && !stopped do
      input.charAt(index) match
        case '!' => found = true
        case '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ',' | ';' | '(' | ')' | '{' |
            '}' | ' ' | '\t' | '\r' | '\n' =>
          stopped = true
        case _ => index += 1
    found
