package com.tjclp.xl.ooxml.xlsb

import java.util.Locale
import scala.util.boundary
import scala.util.boundary.break

/**
 * Worksheet-local PtgList row selectors and column ordinals (MS-XLSB §2.5.98.52). Captions are
 * escaped only when they contain characters with meaning inside a structured reference.
 */
private[xlsb] object XlsbStructuredReference:
  private val rowSelectors = Map(
    0 -> Vector.empty[String],
    1 -> Vector("#All"),
    2 -> Vector("#Headers"),
    4 -> Vector("#Data"),
    6 -> Vector("#Headers", "#Data"),
    8 -> Vector("#Totals"),
    12 -> Vector("#Data", "#Totals"),
    16 -> Vector("#This Row")
  )
  private val rowBits =
    Map("#ALL" -> 1, "#HEADERS" -> 2, "#DATA" -> 4, "#TOTALS" -> 8, "#THIS ROW" -> 16)
  private val specials = Set('[', ']', '#', '@', '\'')
  private def escape(s: String): String =
    s.flatMap(c => if specials(c) then "'" + c else c.toString)
  private def unescape(s: String): String =
    val out = new StringBuilder
    var i = 0
    while i < s.length do
      if s.charAt(i) == '\'' && i + 1 < s.length && specials(s.charAt(i + 1)) then i += 1
      out += s.charAt(i); i += 1
    out.toString

  /** End of the balanced bracketed selector, accounting for Excel's single-quote escapes. */
  def end(s: String, start: Int): Option[Int] =
    var i = start
    var depth = 0
    while i < s.length do
      val c = s.charAt(i); i += 1
      if c == '\'' && i < s.length && specials(s.charAt(i)) then i += 1
      else if c == '[' then depth += 1
      else if c == ']' then
        depth -= 1
        if depth == 0 then return Some(i)
    None

  def render(table: XlsbFormula.Table, flags: Int, a: Int, b: Int): Either[String, String] =
    boundary:
      val cols = flags & 3
      val rows =
        rowSelectors.getOrElse((flags >>> 2) & 31, break(Left("invalid table row selector")))
      def column(i: Int) =
        escape(table.columns.lift(i).getOrElse(break(Left(s"invalid table column $i"))))
      val range = cols match
        case 0 => Vector.empty
        case 1 => Vector(column(a))
        case 2 if b >= a => Vector(column(a), column(b))
        case _ => break(Left("invalid table column selector"))
      val name = table.displayName
      if rows.isEmpty && range.isEmpty then Right(name + "[]")
      else if rows.size + range.size == 1 then Right(name + (rows ++ range).mkString("[", "", "]"))
      else
        def bracket(s: String) = "[" + s + "]"
        val colPart = Option.when(range.nonEmpty)(range.map(bracket).mkString(":"))
        Right(name + (rows.map(bracket) ++ colPart.toList).mkString("[", ",", "]"))

  final case class Fields(flags: Int, first: Int, last: Int)

  /**
   * Parse the optional bracket expression after the table name (or the whole expression for a
   * reference implicitly scoped to the table containing the formula).
   */
  def parse(table: XlsbFormula.Table, expr: String): Either[String, Fields] = boundary:
    def bad(reason: String): Nothing = break(Left(reason))
    if expr.isEmpty || expr == "[]" then break(Right(Fields(0, 0, 0)))
    if expr.headOption != Some('[') || end(expr, 0) != Some(expr.length) then
      bad("unbalanced table selector")
    var body = expr.substring(1, expr.length - 1)
    var rows = 0
    if body.startsWith("@") then { rows = 16; body = body.drop(1) }
    val selectors = Vector.newBuilder[(Char, String)]
    if body.startsWith("[") then
      var pos = 0; var sep = ','
      while pos < body.length do
        if body.charAt(pos) != '[' then bad("expected bracketed table selector")
        val next = end(body, pos).getOrElse(bad("unclosed table selector"))
        selectors += sep -> body.substring(pos + 1, next - 1)
        pos = next
        while pos < body.length && body.charAt(pos).isWhitespace do pos += 1
        if pos < body.length then
          sep = body.charAt(pos)
          if sep != ',' && sep != ':' then bad("expected column span or table selector separator")
          pos += 1
          while pos < body.length && body.charAt(pos).isWhitespace do pos += 1
          if pos == body.length then bad("missing table selector after delimiter")
    else if body.nonEmpty then selectors += ',' -> body
    var cols = Vector.empty[Int]
    var sawColumn = false
    selectors.result().foreach { (sep, raw) =>
      if raw.startsWith("#") then
        if sep == ':' || sawColumn then bad("invalid table row selector position")
        val flag = rowBits.getOrElse(
          raw.trim.toUpperCase(Locale.ROOT),
          bad(s"unknown table row selector $raw")
        )
        if (flag & rows) != 0 then bad("duplicate table row selector")
        rows |= flag
      else
        val name = unescape(raw)
        val idx = table.columns.indexWhere(_.equalsIgnoreCase(name))
        if idx < 0 then bad(s"unknown column '$name' of table '${table.displayName}'")
        if (cols.isEmpty && sep == ':') || (cols.nonEmpty && sep != ':') || cols.size >= 2 then
          bad("invalid table column span")
        cols :+= idx; sawColumn = true
    }
    if !rowSelectors.contains(rows) then bad("invalid combined table row selector")
    val from = cols.headOption.getOrElse(0)
    val to = cols.lastOption.getOrElse(0)
    if to < from then bad("reversed table column span")
    Right(Fields((rows << 2) | cols.size, from, to))
