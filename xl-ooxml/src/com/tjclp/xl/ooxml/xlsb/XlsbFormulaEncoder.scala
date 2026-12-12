package com.tjclp.xl.ooxml.xlsb

import java.nio.ByteBuffer
import java.nio.ByteOrder.LITTLE_ENDIAN
import java.util.Locale
import scala.util.boundary
import scala.util.boundary.break

import com.tjclp.xl.addressing.{ARef, Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}

private[xlsb] object XlsbFormulaEncoder:
  private val externalSheet = java.util.regex.Pattern.compile("""\[[0-9]+\][\p{L}\p{N}_.]*(?=!)""")
  import XlsbFormula.*

  private def le16(n: Int): Vector[Byte] = Vector(n.toByte, (n >>> 8).toByte)
  private def le32(n: Int): Vector[Byte] = le16(n) ++ le16(n >>> 16)
  private def f64(n: Double): Vector[Byte] =
    ByteBuffer.allocate(8).order(LITTLE_ENDIAN).putDouble(n).array().toVector
  private def wide(text: String): Vector[Byte] =
    le16(text.length) ++ Biff12Out.encode(p => text.foreach(c => p.short(c.toInt))).toVector

  private final case class Wire(tokens: Vector[Byte], extra: Vector[Byte] = Vector.empty):
    def ++(other: Wire): Wire = Wire(tokens ++ other.tokens, extra ++ other.extra)
  private def token(id: Int, payload: Vector[Byte] = Vector.empty): Wire = Wire(
    id.toByte +: payload
  )
  private def attr(id: Int, offset: Int): Wire = token(0x19, id.toByte +: le16(offset))

  private final case class Address(row: Int, col: Int, rowRelative: Boolean, colRelative: Boolean)
  private final case class Ref(sheet: Option[String], first: Address, last: Option[Address])
  private final case class Term(
    wire: Wire,
    reference: Option[Ref] = None,
    referenceClassAt: Option[Int] = None,
    childArraySites: Vector[Int] = Vector.empty,
    callable: Boolean = false
  ):
    def arraySites: Vector[Int] = childArraySites ++ referenceClassAt.toList

    /** A dynamic array argument propagates the array class through arithmetic on ranges. */
    def as(c: Char): Wire =
      val sites = c match
        case 'A' => arraySites
        case 'R' | 'B' => referenceClassAt.toList.toVector
        case _ => Vector.empty
      val cls = if c == 'A' then 0x60 else 0x20
      wire.copy(tokens = sites.foldLeft(wire.tokens) { (ts, ix) =>
        if ts(ix) == 0x18.toByte && ts.lift(ix + 1).contains(0x19.toByte) then
          val mode = if c == 'A' then 2 else 0
          ts.updated(ix + 5, ((ts(ix + 5) & ~12) | (mode << 2)).toByte)
        else ts.updated(ix, ((ts(ix) & 0x1f) | cls).toByte)
      })

  private def futureArgument(name: String, i: Int, n: Int): Char =
    name.toUpperCase(Locale.ROOT).stripPrefix("_XLFN.").stripPrefix("_XLWS.") match
      case "LET" => if i % 2 == 0 && i < n - 1 then 'R' else 'A'
      case "LAMBDA" => if i < n - 1 then 'R' else 'A'
      case "XLOOKUP" => if i == 1 || i == 2 then 'A' else 'V'
      case "XMATCH" => if i == 1 then 'A' else 'V'
      case "FILTER" => if i < 2 then 'A' else 'V'
      case "SORTBY" => if i == 0 || i % 2 == 1 then 'A' else 'V'
      case "SORT" | "UNIQUE" | "TAKE" | "DROP" | "TOCOL" | "TOROW" | "CHOOSECOLS" | "CHOOSEROWS" |
          "WRAPROWS" | "WRAPCOLS" | "EXPAND" =>
        if i == 0 then 'A' else 'V'
      case "HSTACK" | "VSTACK" | "MAP" => 'A'
      case "MAXIFS" | "MINIFS" => if i == 0 || i % 2 == 1 then 'R' else 'V'
      case "IFS" | "IFNA" | "SWITCH" | "SEQUENCE" | "SINGLE" | "RANDARRAY" => 'V'
      case _ => 'B'

  private val cellPattern = """(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})""".r
  private val axisRange =
    """(\$?)([A-Za-z]{1,3}|[1-9][0-9]{0,6})\s*:\s*(\$?)([A-Za-z]{1,3}|[1-9][0-9]{0,6})(?![A-Za-z0-9_.$!])""".r
  private val numberPattern = """(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?""".r
  private val operator = binary.map { case (id, (symbol, p)) => symbol -> (id, p) }

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def encode(
    input: String,
    at: ARef,
    context: Context,
    shared: Boolean,
    extendedValidationList: Option[Boolean] = None
  ): XLResult[Array[Byte]] =
    boundary:
      val text = com.tjclp.xl.ooxml.FormulaStorage.toStored(input.trim)
      var i = 0
      def fail(reason: String): Nothing =
        break(Left(XLError.FormulaError(input, s"$reason at character $i")))
      def unsupported(reason: String): Nothing =
        break(
          Left(
            XLError.UnsupportedCapability(
              "encode XLSB formula",
              reason,
              s"at ${at.toA1} in '$input'"
            )
          )
        )
      if text.isEmpty || text.length > 8192 then fail("invalid formula length")
      def ch: Char = if i < text.length then text.charAt(i) else 0.toChar
      def ws(): Unit = while i < text.length && ch.isWhitespace do i += 1
      def accept(c: Char): Boolean =
        val ok = ch == c && i < text.length
        if ok then i += 1
        ok
      def quoted(delim: Char): String =
        i += 1
        val out = new StringBuilder
        var closed = false
        while !closed && i < text.length do
          val c = ch
          i += 1
          if c != delim || accept(delim) then out += c else closed = true
        if !closed then fail("unterminated quoted text")
        out.toString
      def nameChar(c: Char): Boolean =
        c.isLetterOrDigit || c == '_' || c == '$' || c == '.' || c == '\\'
      // An unquoted external sheet is written [book-index]Sheet!A1. Match only a
      // complete qualifier, so ordinary structured references keep their own grammar.
      def externalQualifier(): Option[String] =
        val m = externalSheet.matcher(text)
        m.region(i, text.length)
        Option.when(m.lookingAt())(m.group())
      def word(): String =
        val begin = i
        while i < text.length && nameChar(ch) do i += 1
        if begin == i then fail("expected name or A1 reference")
        text.substring(begin, i)
      def number(): (String, Double) =
        val m = numberPattern.pattern.matcher(text).region(i, text.length)
        if !m.lookingAt() then fail("invalid number")
        val n = m.group()
        i = m.end()
        // Numeric formula constants use Xnum too. Guard against underflow to zero as well
        // as denormals and infinities. A literal zero with a very small exponent remains zero.
        val value = n.toDoubleOption
          .filter(XlsbNumber.normalOrZero)
          .getOrElse(fail("number outside the Excel binary64 range"))
        if value == 0.0 && n.takeWhile(c => c != 'E' && c != 'e').exists(c => c >= '1' && c <= '9')
        then fail("nonzero formula literal underflows Excel binary64")
        n -> value
      def error(): Int =
        val found = errors.toVector.sortBy(-_._2.length).find { (_, s) =>
          text.regionMatches(true, i, s, 0, s.length)
        }
        found match
          case Some((code, name)) => i += name.length; code
          case None => unsupported("unmodeled error literal")
      def address(s: String): Option[Address] = s match
        case cellPattern(colAnchor, colText, rowAnchor, rowText) =>
          for
            col <- Column.fromLetter(colText.toUpperCase(Locale.ROOT)).toOption
            row <- rowText.toIntOption if row <= Row.MaxIndex0 + 1
          yield Address(row - 1, col.index0, rowAnchor.isEmpty, colAnchor.isEmpty)
        case _ => None
      def indexOf[K](symbols: Map[K, String], value: String)(using Ordering[K]): Option[K] =
        symbols.iterator.collect { case (id, s) if s.equalsIgnoreCase(value) => id }.minOption
      def refTerm(r: Ref): Term =
        def rc(a: Address): (Int, Int) =
          val row = if shared && a.rowRelative then a.row - at.row.index0 else a.row
          val col =
            if shared && a.colRelative then (a.col - at.col.index0) & Column.MaxIndex0 else a.col
          row -> (col | (if a.rowRelative then 0x8000 else 0) | (if a.colRelative then 0x4000
                                                                 else 0))
        val (row, col) = rc(r.first)
        val (base, prefix) = r.sheet match
          case None => ((if shared then 0x4c else 0x44), Vector.empty[Byte])
          case Some(s) =>
            if shared && extendedValidationList.isEmpty then
              unsupported("3-D reference in shared formula definition")
            val idx = indexOf(context.sheets, s)
              .filter(n => n >= 0 && n <= 65535)
              .getOrElse(unsupported(s"unknown sheet qualifier '$s'"))
            (0x5a, le16(idx))
        val result = r.last match
          case None => token(base, prefix ++ le32(row) ++ le16(col))
          case Some(b) =>
            val (lastRow, lastCol) = rc(b)
            token(base + 1, prefix ++ le32(row) ++ le32(lastRow) ++ le16(col) ++ le16(lastCol))
        Term(result, Some(r), referenceClassAt = Some(0))
      def fullAxis(sheet: Option[String]): Option[Term] =
        val m = axisRange.pattern.matcher(text).region(i, text.length)
        if !m.lookingAt() then None
        else
          val s1 = m.group(2)
          val s2 = m.group(4)
          val relative1 = m.group(1).isEmpty
          val relative2 = m.group(3).isEmpty
          val result =
            if s1.headOption.exists(_.isLetter) && s2.headOption.exists(_.isLetter) then
              for
                a <- Column.fromLetter(s1.toUpperCase(Locale.ROOT)).toOption
                b <- Column.fromLetter(s2.toUpperCase(Locale.ROOT)).toOption
              yield (
                Address(0, a.index0, false, relative1),
                Address(Row.MaxIndex0, b.index0, false, relative2)
              )
            else
              for
                a <- s1.toIntOption if a >= 1 && a <= Row.MaxIndex0 + 1
                b <- s2.toIntOption if b >= 1 && b <= Row.MaxIndex0 + 1
              yield (
                Address(a - 1, 0, relative1, false),
                Address(b - 1, Column.MaxIndex0, relative2, false)
              )
          result.map { (a, b) =>
            i = m.end()
            refTerm(Ref(sheet, a, Some(b)))
          }

      def referenceOp(left: Term, right: Term, id: Int): Term =
        if left.referenceClassAt.isEmpty || right.referenceClassAt.isEmpty then
          fail("reference operator requires two reference operands")
        val body = left.as('R') ++ right.as('R') ++ token(id)
        Term(token(0x49, le16(body.tokens.size)) ++ body, referenceClassAt = Some(0))

      def tableTerm(name: Option[String]): Option[Term] =
        val source = name match
          case Some(n) => context.tableByName.get(n.toUpperCase(Locale.ROOT))
          case None =>
            context.tables.find { (_, t) =>
              context.currentSheet.exists(_.equalsIgnoreCase(t.sheet)) && t.range.contains(at)
            }
        source.map { (id, table) =>
          val sel = if ch == '[' then
            val next = XlsbStructuredReference
              .end(text, i)
              .getOrElse(fail("unterminated structured reference"))
            val body = text.substring(i, next); i = next; body
          else ""
          val fields = XlsbStructuredReference.parse(table, sel).fold(fail, identity)
          val xti = indexOf(context.sheets, table.sheet).getOrElse(
            unsupported(s"missing table sheet '${table.sheet}'")
          )
          val payload =
            Vector(0x19.toByte) ++ le16(xti) ++ le16(fields.flags | 0x400) ++ le32(id) ++ le16(
              fields.first
            ) ++ le16(fields.last)
          Term(token(0x18, payload), referenceClassAt = Some(0))
        }
      def qualifiedOperand(sheet: String): Term =
        if text.regionMatches(true, i, "#REF!", 0, 5) then
          i += 5
          val xti = indexOf(context.sheets, sheet).getOrElse(
            unsupported(s"unresolved sheet '$sheet' for deleted reference")
          )
          if xti < 0 || xti > 65535 then fail("sheet index outside BIFF12 bounds")
          // The XML spelling of a deleted 3-D point or area is identical. The canonical
          // RefErr3d retains the sheet and the error; a source-backed edit keeps original tokens.
          Term(token(0x5c, le16(xti) ++ Vector.fill(6)(0.toByte)), referenceClassAt = Some(0))
        else if ch == '\'' then qualifiedTerm(sheet, quoted('\''))
        else fullAxis(Some(sheet)).getOrElse(qualifiedTerm(sheet, word()))

      def qualifiedTerm(sheet: String, id: String): Term =
        if ch == '[' && sheet.startsWith("[") then
          val end = sheet.indexOf(']')
          val book = sheet
            .slice(1, end)
            .toIntOption
            .filter(_ > 0)
            .getOrElse(fail("invalid external workbook index"))
          val exact = if end + 1 < sheet.length then indexOf(context.sheets, sheet) else None
          val xti = exact
            .orElse(context.bookXtis.iterator.collect { case (i, b) if b == book => i }.minOption)
            .getOrElse(unsupported(s"unresolved external workbook [$book]"))
          if xti < 0 || xti > 65535 || id.length > 255 then
            fail("invalid external table identifier")
          val next = XlsbStructuredReference
            .end(text, i)
            .getOrElse(fail("unterminated external table selector"))
          val (rows, columns) =
            XlsbStructuredReference.selector(text.slice(i, next)).fold(fail, identity)
          i = next
          val flags = 0x2400 | (rows << 2) | columns.size
          val payload =
            Vector(0x18.toByte, 0x19.toByte) ++ le16(xti) ++ le16(flags) ++ le32(-1) ++ le32(0)
          val selectors =
            if columns.isEmpty then Vector.empty
            else
              le16(0) ++ Vector(columns.size.toByte) ++ columns.zipWithIndex.flatMap((name, k) =>
                Vector((if k + 1 < columns.size then 1 else 0).toByte) ++ le16(2) ++ wide(name)
              )
          val aux =
            Vector((if columns.isEmpty then 0 else 1).toByte) ++ le16(rows) ++ wide(id) ++ selectors
          Term(Wire(payload, aux), referenceClassAt = Some(0))
        else
          context.externalNameIndex(sheet, id) match
            case Some((xti, index)) =>
              Term(
                token(0x59, le16(xti) ++ le32(index)),
                referenceClassAt = Some(0),
                callable = true
              )
            case None =>
              address(id).fold(named(sheet + "!" + id))(a => refTerm(Ref(Some(sheet), a, None)))

      def named(s: String): Term =
        if s.startsWith("[0]!") then
          val id = indexOf(context.selfNames, s).getOrElse(
            unsupported(s"unresolved workbook-defined name '$s'")
          )
          context.selfGlobalXtis.minOption match
            case Some(xti) =>
              Term(token(0x59, le16(xti) ++ le32(id)), referenceClassAt = Some(0), callable = true)
            case None => Term(token(0x43, le32(id)), referenceClassAt = Some(0), callable = true)
        else
          indexOf(context.names, s) match
            case Some(id) if id > 0 => Term(token(0x43, le32(id)), referenceClassAt = Some(0))
            case _ =>
              indexOf(context.externalNames, s).orElse(for
                xti <- context.selfGlobalXtis.minOption; id <- indexOf(context.selfNames, s)
              yield (xti, id)) match
                case Some((xti, id)) if xti >= 0 && xti <= 65535 && id > 0 =>
                  Term(token(0x59, le16(xti) ++ le32(id)), referenceClassAt = Some(0))
                case _ => unsupported(s"unresolved defined name '$s'")

      def invoke(fn: Wire, args: Vector[Term], name: String): Term =
        if args.size > 254 then fail("too many arguments")
        val operands = args.zipWithIndex.foldLeft(fn) { case (body, (a, ix)) =>
          body ++ a.as(futureArgument(name, ix, args.size))
        }
        val wire = operands ++ token(0x42, (args.size + 1).toByte +: le16(255))
        val callable = name.toUpperCase(Locale.ROOT) match
          case "_XLFN.LAMBDA" | "_XLFN.LET" => true
          case _ => false
        Term(
          wire,
          referenceClassAt = Option.when(callable)(operands.tokens.size),
          callable = callable
        )

      def emitCall(name: String, args: Vector[Term]): Term =
        XlsbFunctions.byName.get(name.toUpperCase(Locale.ROOT)) match
          case None => invoke(named(name).as('R'), args, name)
          case Some(fn) =>
            val n = args.length
            if !fn.accepts(n) then fail(s"invalid arity $n for ${fn.name}")
            val values = args.zipWithIndex.map { (a, ix) => a.as(fn.argument(ix)) }
            val call =
              if fn.min == fn.max then token(0x41, le16(fn.id))
              else token(0x42, n.toByte +: le16(fn.id))
            val emitted = fn.id match
              case 4 if n == 1 => values(0) ++ attr(16, 0)
              case 1 | 480 | 100 =>
                // IF/IFERROR/CHOOSE jumps count bytes in rgce only (§2.5.98.88).
                val branches = values.drop(1)
                val branchBytes = branches.map(_.tokens.length + 4)
                val go = branches.indices.map(j =>
                  attr(8, branchBytes.drop(j + 1).sum + call.tokens.length - 1)
                )
                val control =
                  if fn.id != 100 then
                    attr(if fn.id == 1 then 2 else 128, branchBytes.headOption.getOrElse(0))
                  else
                    val base = 2 * (branches.size + 1)
                    val offsets = branchBytes.scanLeft(base)(_ + _)
                    token(0x19, Vector(4.toByte) ++ le16(branches.size) ++ offsets.flatMap(le16))
                branches.zip(go).foldLeft(values(0) ++ control) { case (acc, (v, jump)) =>
                  acc ++ v ++ jump
                } ++ call
              case _ => values.foldLeft(Wire(Vector.empty))(_ ++ _) ++ call
            val referenceClassAt = Option.when(Set(1, 29, 78, 100, 148).contains(fn.id))(
              emitted.tokens.length - call.tokens.length
            )
            Term(emitted, referenceClassAt = referenceClassAt)
      def arrayLiteral(): Term =
        i += 1
        val payload = Vector.newBuilder[Byte]
        var cols = 0
        var current = 0
        var rows = 0
        var done = false
        while !done do
          ws()
          val bytes =
            if ch == '"' then
              val s = quoted('"')
              if s.length > 255 then fail("array string exceeds 255 code units")
              1.toByte +: wide(s)
            else if ch == '#' then Vector(4.toByte, error().toByte, 0, 0, 0)
            else if ch.isLetter then
              word().toUpperCase(Locale.ROOT) match
                case "TRUE" => Vector[Byte](2, 1)
                case "FALSE" => Vector[Byte](2, 0)
                case _ => fail("expected scalar array literal")
            else
              val sign = if accept('-') then -1 else { accept('+'); 1 }
              0.toByte +: f64(sign * number()._2)
          payload ++= bytes
          current += 1
          ws()
          if !accept(',') then
            if rows == 0 then cols = current else if cols != current then fail("ragged array")
            rows += 1
            current = 0
            done = accept('}')
            if !done && !accept(';') then fail("expected array delimiter")
        Term(
          Wire(
            0x60.toByte +: Vector.fill(14)(0.toByte),
            le32(rows) ++ le32(cols) ++ payload.result()
          )
        )
      def arguments(depth: Int): Vector[Term] =
        val args = Vector.newBuilder[Term]
        ws()
        if !accept(')') then
          var done = false
          while !done do
            ws()
            args += (if ch == ')' || ch == ',' then Term(token(0x16)) else expr(1, depth + 1))
            ws()
            done = accept(')')
            if !done && !accept(',') then fail("expected comma or closing parenthesis")
        args.result()
      def primary(depth: Int): Term =
        ws()
        if depth > 150 then fail("formula nesting limit exceeded")
        fullAxis(None) match
          case Some(ref) => ref
          case None => atom(depth)
      def atom(depth: Int): Term =
        ch match
          case '+' | '-' =>
            val op = ch
            i += 1
            val inner = expr(7, depth + 1)
            Term(
              inner.wire ++ token(if op == '+' then 0x12 else 0x13),
              childArraySites = inner.arraySites
            )
          case '(' =>
            i += 1
            val e = expr(1, depth + 1, allowUnion = true)
            ws()
            if !accept(')') then fail("missing closing parenthesis")
            e.copy(wire = e.wire ++ token(0x15), reference = None)
          case '"' =>
            val value = quoted('"')
            if value.length > 255 then fail("formula string exceeds 255 code units")
            Term(token(0x17, wide(value)))
          case '{' => arrayLiteral()
          case '#' => Term(token(0x1c, Vector(error().toByte)))
          case '[' if externalQualifier().nonEmpty =>
            val sheet = externalQualifier().getOrElse("")
            i += sheet.length + 1
            qualifiedOperand(sheet)
          case '[' =>
            tableTerm(None).getOrElse(unsupported("structured reference outside its owning table"))
          case c if c.isDigit || c == '.' =>
            val (s, n) = number()
            Term(
              s.toIntOption
                .filter(v => v >= 0 && v <= 65535)
                .fold(token(0x1f, f64(n)))(v => token(0x1e, le16(v)))
            )
          case _ =>
            val name = if ch == '\'' then quoted('\'') else word()
            if accept('!') then qualifiedOperand(name)
            else if accept('(') then emitCall(name, arguments(depth))
            else if ch == '[' || context.tableByName.contains(name.toUpperCase(Locale.ROOT)) then
              tableTerm(Some(name)).getOrElse(unsupported(s"unknown table '$name'"))
            else if name.equalsIgnoreCase("TRUE") || name.equalsIgnoreCase("FALSE") then
              Term(
                token(0x1d, Vector(if name.equalsIgnoreCase("TRUE") then 1.toByte else 0.toByte))
              )
            else address(name).fold(named(name))(a => refTerm(Ref(None, a, None)))
      def expr(min: Int, depth: Int, allowUnion: Boolean = false): Term =
        var left = primary(depth)
        var done = false
        while !done do
          val beforeSpaces = i
          ws()
          val intersection = i > beforeSpaces && left.referenceClassAt.nonEmpty && (nameChar(
            ch
          ) || ch == '(' || ch == '\'')
          if ch == '(' && left.callable && !intersection then
            i += 1
            left = invoke(left.as('R'), arguments(depth), "")
          else if ch == '%' && 6 >= min then
            i += 1
            left = Term(left.wire ++ token(0x14), childArraySites = left.arraySites)
          else
            val op =
              if intersection then " "
              else if i >= text.length then ""
              else
                val two = text.slice(i, i + 2)
                if two == "<>" || two == "<=" || two == ">=" then two else ch.toString
            operator.get(op) match
              case Some((id, prec)) if (op != "," || allowUnion) && prec >= min =>
                if op != " " then i += op.length
                val right = expr(prec + 1, depth + 1, allowUnion)
                left =
                  if id == 17 then
                    (left.reference, right.reference) match
                      case (Some(a), Some(b))
                          if a.last.isEmpty && b.last.isEmpty && (b.sheet.isEmpty || a.sheet == b.sheet) =>
                        refTerm(a.copy(last = Some(b.first)))
                      case _ => referenceOp(left, right, id)
                  else if id == 15 || id == 16 then referenceOp(left, right, id)
                  else
                    Term(
                      left.wire ++ right.wire ++ token(id),
                      childArraySites =
                        left.arraySites ++ right.arraySites.map(_ + left.wire.tokens.size)
                    )
              case _ =>
                if intersection then i = beforeSpaces
                done = true
        left
      val result = expr(1, 0, allowUnion = true)
      val wire = if extendedValidationList.contains(true) then result.as('R') else result.wire
      ws()
      if i != text.length then unsupported(s"formula syntax at character $i")
      if wire.tokens.length > maxTokens then fail("formula exceeds token byte limit")
      Right(
        (le32(wire.tokens.length) ++ wire.tokens ++ le32(wire.extra.length) ++ wire.extra).toArray
      )
