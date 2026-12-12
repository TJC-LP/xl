package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary
import scala.util.boundary.break

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * MS-XLSB CellParsedFormula and SharedParsedFormula. Coordinates are zero-based. A decoded formula
 * retains its complete original payload, including token classes, attributes and ancillary data.
 * Unresolved workbook indices and unmodeled tokens stay opaque.
 */
object XlsbFormula:
  /** Workbook-resident ListObject addressed by a PtgList. Columns are in physical table order. */
  final case class Table(
    sheet: String,
    name: String,
    displayName: String,
    range: CellRange,
    columns: Vector[String]
  )

  /**
   * Sheet keys are XTI indices, name keys are one-based BrtName indices. Table map keys preserve
   * the 32-bit idList field (including its upper bit).
   */

  final case class Context(
    sheets: Map[Int, String] = Map.empty,
    names: Map[Int, String] = Map.empty,
    externalNames: Map[(Int, Int), String] = Map.empty,
    tables: Map[Int, Table] = Map.empty,
    currentSheet: Option[String] = None,
    externalBooks: Map[Int, Int] = Map.empty,
    externalDefinitions: Map[Int, XlsbExternalNames.Symbols] = Map.empty,
    externalBookScopes: Set[Int] = Set.empty,
    deletedXtis: Set[Int] = Set.empty,
    selfGlobalXtis: Set[Int] = Set.empty,
    selfNames: Map[Int, String] = Map.empty
  ):
    private[xlsb] lazy val bookXtis: Map[Int, Int] =
      sheets.flatMap((i, s) =>
        Option
          .when(s.startsWith("["))(s.drop(1).takeWhile(_ != ']').toIntOption.filter(_ > 0))
          .flatten
          .map(i -> _)
      ) ++ externalBooks

    /**
     * External name IDs are 1-based positions in the original supplier's name list. Resolve a
     * requested (XTI, name ID) lazily rather than building a Cartesian product of tabs/names.
     */
    private lazy val externalSheetIndices =
      sheets.toVector.groupMapReduce((_, s) => s.toUpperCase(java.util.Locale.ROOT))(_._1)(math.min)
    private lazy val externalGlobalIndices = externalBookScopes.iterator
      .flatMap(i => bookXtis.get(i).map(_ -> i))
      .toVector
      .groupMapReduce(_._1)(_._2)(math.min)
    private[xlsb] def externalName(xti: Int, id: Int): Option[String] =
      if selfGlobalXtis(xti) then selfNames.get(id)
      else
        externalNames.get((xti, id)).orElse {
          for
            book <- bookXtis.get(xti)
            symbols <- externalDefinitions.get(book)
            n <- symbols.names.lift(id - 1)
            linked = sheets.get(xti)
            if externalBookScopes(xti) || linked.nonEmpty
            tab = linked
              .flatMap(s =>
                symbols.byTab.get(s.stripPrefix(s"[$book]").toUpperCase(java.util.Locale.ROOT))
              )
              .getOrElse(-1)
            key = n._1.toUpperCase(java.util.Locale.ROOT)
            if symbols.dde || symbols.byName.get(key -> n._2).contains(id)
            qualifier <- n._2 match
              case Some(local) =>
                symbols.tabs
                  .lift(local)
                  .map(s => com.tjclp.xl.addressing.SheetName.quoteForFormula(s"[$book]$s"))
              case None
                  if externalBookScopes(xti) || (tab >= 0 && symbols.byName.contains(
                    key -> Some(tab)
                  )) =>
                Some(s"[$book]")
              case None => linked.map(com.tjclp.xl.addressing.SheetName.quoteForFormula)
          yield qualifier + "!" + (if symbols.dde then "'" + n._1.replace("'", "''") + "'"
                                   else n._1)
        }
    private[xlsb] def externalNameIndex(qualifier: String, name: String): Option[(Int, Int)] =
      val end = qualifier.indexOf(']')
      if !qualifier.startsWith("[") || end < 2 then None
      else
        for
          book <- qualifier.slice(1, end).toIntOption.filter(_ > 0)
          info <- externalDefinitions.get(book)
          scope = qualifier.drop(end + 1)
          tab = info.byTab.getOrElse(scope.toUpperCase(java.util.Locale.ROOT), -1)
          xti <-
            if scope.isEmpty then externalGlobalIndices.get(book)
            else externalSheetIndices.get(qualifier.toUpperCase(java.util.Locale.ROOT))
          key = name.toUpperCase(java.util.Locale.ROOT)
          id <- info.exactItems
            .get(name)
            .orElse(if tab < 0 then None else info.byName.get(key -> Some(tab)))
            .orElse(info.byName.get(key -> None))
        yield (xti, id)

    private[xlsb] lazy val tableByName: Map[String, (Int, Table)] =
      val aliases = tables.toVector.flatMap { (i, t) =>
        Vector(t.name, t.displayName)
          .distinctBy(_.toUpperCase(java.util.Locale.ROOT))
          .map(n => n.toUpperCase(java.util.Locale.ROOT) -> (i, t))
      }
      aliases.groupMap(_._1)(_._2).collect { case (key, Vector(only)) => key -> only }

  enum Decoded(val original: Vector[Byte]):
    case Expression(text: String, bytes: Vector[Byte]) extends Decoded(bytes)
    case SharedAnchor(anchor: ARef, bytes: Vector[Byte]) extends Decoded(bytes)
    case Opaque(reason: String, bytes: Vector[Byte]) extends Decoded(bytes)

  private[xlsb] val maxTokens = 16384
  private[xlsb] val errors = Map(
    0 -> "#NULL!",
    7 -> "#DIV/0!",
    15 -> "#VALUE!",
    23 -> "#REF!",
    29 -> "#NAME?",
    36 -> "#NUM!",
    42 -> "#N/A",
    43 -> "#GETTING_DATA"
  )
  // Increasing binding strength. Excel exponentiation is left associative.
  private[xlsb] val binary = Map(
    3 -> ("+", 3),
    4 -> ("-", 3),
    5 -> ("*", 4),
    6 -> ("/", 4),
    7 -> ("^", 5),
    8 -> ("&", 2),
    9 -> ("<", 1),
    10 -> ("<=", 1),
    11 -> ("=", 1),
    12 -> (">=", 1),
    13 -> (">", 1),
    14 -> ("<>", 1),
    15 -> (" ", 9),
    16 -> (",", 8),
    17 -> (":", 10)
  )

  private[xlsb] def spelling(n: Double): String =
    com.tjclp.xl.ooxml.XmlUtil
      .plainNumber(BigDecimal(java.math.BigDecimal.valueOf(n).stripTrailingZeros))

  private[xlsb] def quote(s: String): String = "\"" + s.replace("\"", "\"\"") + "\""

  private final case class Expr(text: String, precedence: Int = 11):
    def operand(at: Int, right: Boolean = false): String =
      if precedence < at || (right && precedence == at) then "(" + text + ")" else text

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Input(data: ByteBuffer, var pos: Int, end: Int, fail: String => Nothing):
    def left: Int = end - pos
    def take(n: Int): Int =
      if n < 0 || n > left then fail(s"truncated field at byte $pos")
      val i = pos
      pos += n
      i
    def u8(): Int = data.get(take(1)) & 0xff
    def u16(): Int = data.getShort(take(2)) & 0xffff
    def i32(): Int = data.getInt(take(4))
    def f64(): Double =
      val n = data.getDouble(take(8))
      if n.isFinite then n else fail("non-finite formula number")
    def string(): String =
      val n = u16()
      Biff12.codeUnits(data, take(n * 2), n)

  /** `shared` selects the origin-relative 3-D coordinate encoding used in shared formulas. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def decode(
    bytes: Array[Byte],
    at: ARef,
    context: Context = Context(),
    shared: Boolean = false
  ): XLResult[Decoded] =
    boundary:
      def bad(reason: String): Nothing =
        break(Left(XLError.ParseError(s"XLSB formula at ${at.toA1}", reason)))
      val data = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)
      val frame = new Input(data, 0, bytes.length, bad)
      val cce = frame.i32()
      if cce < 1 || cce > maxTokens then bad(s"invalid formula token length $cce")
      val tokenStart = frame.take(cce)
      val cb = frame.i32()
      if cb < 0 || cb != frame.left then bad(s"invalid ancillary length $cb")
      val tokens = new Input(data, tokenStart, tokenStart + cce, bad)
      val extra = new Input(data, frame.pos, bytes.length, bad)
      lazy val original = bytes.toVector
      def opaque(reason: String): Nothing = break(Right(Decoded.Opaque(reason, original)))

      var stack = List.empty[Expr]
      def push(e: Expr): Unit =
        if e.text.length > 32767 then opaque("rendered formula exceeds the text limit")
        stack = e :: stack
      def pop(): Expr = stack match
        case first :: rest => stack = rest; first
        case Nil => bad("formula token stack underflow")
      def argList(n: Int): List[String] =
        List
          .fill(n)(pop())
          .reverse
          .map(e => if e.precedence == 8 then "(" + e.text + ")" else e.text)
      def err(in: Input): String =
        val code = in.u8()
        errors.getOrElse(code, opaque(s"unmodeled error code $code"))
      def bool(in: Input): String = in.u8() match
        case 0 => "FALSE"
        case 1 => "TRUE"
        case n => bad(s"invalid Boolean $n")

      final case class RenderedAddress(colText: String, rowText: String):
        def cell: String = colText + rowText
      def address(row: Int, packed: Int, offset: Boolean): RenderedAddress =
        val c = packed & 0x3fff
        val colRel = (packed & 0x4000) != 0
        val rowRel = (packed & 0x8000) != 0
        if row < (if offset && rowRel then -Row.MaxIndex0 else 0) || row > Row.MaxIndex0 then
          bad(s"invalid formula row $row")
        val actualRow = if offset && rowRel then (row + at.row.index0) & Row.MaxIndex0 else row
        val actualCol = if offset && colRel then (c + at.col.index0) & Column.MaxIndex0 else c
        RenderedAddress(
          (if colRel then "" else "$") + Column.from0(actualCol).toLetter,
          (if rowRel then "" else "$") + (actualRow + 1)
        )
      def sheetQualifier(i: Int): String =
        SheetName.quoteForFormula(context.sheets.getOrElse(i, opaque(s"unresolved XTI $i"))) + "!"
      def reference(area: Boolean, offset: Boolean, deleted: Boolean): String =
        if deleted then
          tokens.take(if area then 12 else 6)
          "#REF!"
        else if area then
          val first = tokens.i32()
          val last = tokens.i32()
          val firstCol = tokens.u16()
          val lastCol = tokens.u16()
          val a = address(first, firstCol, offset)
          val b = address(last, lastCol, offset)
          if first == 0 && last == Row.MaxIndex0 && (firstCol & 0x8000) == 0 && (lastCol & 0x8000) == 0
          then a.colText + ":" + b.colText
          else if (firstCol & 0x7fff) == 0 && (lastCol & 0x7fff) == Column.MaxIndex0 then
            a.rowText + ":" + b.rowText
          else a.cell + ":" + b.cell
        else address(tokens.i32(), tokens.u16(), offset).cell
      def arrayConstant(): String =
        tokens.take(14)
        val rows = extra.i32()
        val cols = extra.i32()
        if rows <= 0 || cols <= 0 || rows.toLong * cols > extra.left / 2 then
          bad("invalid array dimensions")
        if rows.toLong * cols > 16384 then opaque("array is too large for formula text")
        val out = new StringBuilder("{")
        var i = 0
        while i < rows * cols do
          if i > 0 then out += (if i % cols == 0 then ';' else ',')
          val v = extra.u8() match
            case 0 => spelling(extra.f64())
            case 1 => quote(extra.string())
            case 2 => bool(extra)
            case 4 => val e = err(extra); extra.take(3); e
            case n => opaque(s"unmodeled array element $n")
          out ++= v
          if out.length > 32767 then opaque("array is too large for formula text")
          i += 1
        out.append('}').toString

      while tokens.left > 0 do
        val tag = tokens.u8()
        if tag >= 128 then bad(s"invalid token $tag")
        val kind = if tag < 32 then tag else 0x20 | (tag & 0x1f)
        kind match
          case 0x01 =>
            val row = tokens.i32()
            val col = extra.i32()
            if cce != 5 || cb != 4 || row < 0 || row > Row.MaxIndex0 || col < 0 || col > Column.MaxIndex0
            then bad("invalid PtgExp")
            break(Right(Decoded.SharedAnchor(ARef.from0(col, row), original)))
          case n if binary.contains(n) =>
            val (op, p) = binary(n)
            val rhs = pop()
            val lhs = pop()
            push(Expr(lhs.operand(p) + op + rhs.operand(p, right = true), p))
          case 0x12 | 0x13 => push(Expr((if kind == 0x12 then "+" else "-") + pop().operand(7), 7))
          case 0x14 => push(Expr(pop().operand(6) + "%", 6))
          case 0x15 => push(Expr("(" + pop().text + ")"))
          case 0x16 => push(Expr(""))
          case 0x17 => push(Expr(quote(tokens.string())))
          case 0x18 =>
            val ext = tokens.u8()
            if ext != 0x19 then opaque(f"unmodeled extended token 0x$ext%02x")
            val ixti = tokens.u16()
            val flags = tokens.u16()
            val id = tokens.i32()
            val a = tokens.u16()
            val b = tokens.u16()
            val invalid = (flags & 0x1000) != 0 || context.deletedXtis(ixti)
            if (flags & 0x2000) != 0 then
              val hasColumns = extra.u8(); val rows = extra.u16() & 31; val table = extra.string()
              if table.isEmpty || table.length > 255 then bad("invalid external table name")
              val columns = hasColumns match
                case 0 => Vector.empty
                case 1 =>
                  extra.u16(); val count = extra.u8()
                  if count != 1 && count != 2 then bad("invalid external table column count")
                  Vector.tabulate(count) { i =>
                    val notLast = extra.u8(); val reserved = extra.u16()
                    if notLast != (if i + 1 < count then 1 else 0) || reserved != 2 then
                      bad("invalid external table column")
                    val name = extra.string();
                    if name.isEmpty then bad("empty external table column"); name
                  }
                case _ => bad("invalid external table column flag")
              if invalid then push(Expr("#REF!"))
              else
                val book = context.bookXtis.getOrElse(
                  ixti,
                  opaque(s"unresolved external table workbook in XTI $ixti")
                )
                val reference =
                  XlsbStructuredReference.renderNames(table, rows, columns).fold(bad, identity)
                push(Expr(s"[$book]!$reference"))
            else if invalid then push(Expr("#REF!"))
            else
              val table = context.tables.getOrElse(
                id,
                opaque(s"unresolved table ${Integer.toUnsignedLong(id)}")
              )
              push(Expr(XlsbStructuredReference.render(table, flags, a, b).fold(bad, identity)))
          case 0x19 =>
            val attr = tokens.u8()
            val value = tokens.u16()
            attr match
              case 0x10 => push(Expr("SUM" + argList(1).mkString("(", ",", ")")))
              case 0x04 => tokens.take(2 * (1 + value)); ()
              case 0x00 | 0x01 | 0x02 | 0x08 | 0x20 | 0x21 | 0x40 | 0x41 | 0x80 => ()
              case _ => opaque(s"unmodeled PtgAttr $attr")
          case 0x1c => push(Expr(err(tokens)))
          case 0x1d => push(Expr(bool(tokens)))
          case 0x1e => push(Expr(tokens.u16().toString))
          case 0x1f => push(Expr(spelling(tokens.f64())))
          case 0x20 => push(Expr(arrayConstant()))
          case 0x21 | 0x22 =>
            val count = Option.when(kind == 0x22)(tokens.u8())
            val id = tokens.u16()
            if id == 255 && count.exists(_ >= 1) then
              val args = argList(count.getOrElse(0))
              args match
                case fn :: rest => push(Expr(fn + rest.mkString("(", ",", ")")))
                case Nil => bad("user function missing its name")
            else
              val fn = XlsbFunctions.byId.getOrElse(id, opaque(s"unmodeled function ID $id"))
              if count.isEmpty && fn.min != fn.max then bad(s"missing arity for ${fn.name}")
              val n = count.getOrElse(fn.min)
              if !fn.accepts(n) then bad(s"invalid argument count $n for ${fn.name}")
              push(Expr(fn.name + argList(n).mkString("(", ",", ")")))
          case 0x23 =>
            val id = tokens.i32()
            push(Expr(context.names.getOrElse(id, opaque(s"unresolved name $id"))))
          case 0x24 | 0x25 | 0x2a | 0x2b | 0x2c | 0x2d | 0x3a | 0x3b | 0x3c | 0x3d =>
            val xti = Option.when(kind >= 0x3a)(tokens.u16())
            val missingSheet = xti.exists(context.deletedXtis)
            val prefix = xti.filterNot(context.deletedXtis).fold("")(sheetQualifier)
            val deleted = missingSheet || Set(0x2a, 0x2b, 0x3c, 0x3d).contains(kind)
            val relative = kind == 0x2c || kind == 0x2d || (kind >= 0x3a && shared)
            push(Expr(prefix + reference((kind & 1) == 1, relative, deleted)))
          case 0x26 =>
            tokens.take(6)
            val count = extra.i32()
            if count < 0 || count > extra.left / 16 then bad("invalid memory area count")
            extra.take(16 * count)
          case 0x27 | 0x28 => tokens.take(6)
          case 0x29 => tokens.take(2)
          case 0x39 =>
            val ixti = tokens.u16()
            val id = tokens.i32()
            push(
              Expr(
                if context.deletedXtis(ixti) then "#REF!"
                else
                  context
                    .externalName(ixti, id)
                    .getOrElse(opaque(s"unresolved external name $ixti/$id"))
              )
            )
          case _ => opaque(f"unmodeled token 0x$tag%02x")
      if extra.left != 0 then bad("unused formula ancillary data")
      stack match
        case e :: Nil if e.text.nonEmpty =>
          Right(Decoded.Expression(com.tjclp.xl.ooxml.FormulaStorage.fromStored(e.text), original))
        case _ => bad("formula does not end in a single expression")

  def encode(
    expression: String,
    at: ARef,
    context: Context = Context(),
    shared: Boolean = false
  ): XLResult[Array[Byte]] =
    XlsbFormulaEncoder.encode(expression, at, context, shared)
