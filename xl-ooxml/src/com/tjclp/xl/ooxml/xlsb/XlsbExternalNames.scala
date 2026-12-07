package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Locale
import scala.util.boundary
import scala.util.boundary.break
import scala.xml.{Elem, Null, UnprefixedAttribute}
import com.tjclp.xl.addressing.{ARef, Anchor, Column, SheetName}
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * External-name definitions use the compact ExtPtg family, which is distinct from a worksheet's
 * ParsedFormula. A zero-byte value is a valid declaration for an unavailable external definition.
 */
private[xl] object XlsbExternalNames:
  final case class Name(
    spelling: String,
    scope: Option[Int],
    builtin: Boolean,
    text: Option[String],
    wire: Vector[Byte]
  ):
    def xml: Elem =
      var e = <definedName name={
        if builtin && !spelling.startsWith("_xlnm.") then "_xlnm." + spelling else spelling
      }/>
      scope.foreach(i => e = e % new UnprefixedAttribute("sheetId", i.toString, Null))
      text.foreach(s => e = e % new UnprefixedAttribute("refersTo", s, Null))
      e
    def write(out: Biff12Out): Unit =
      out.record(577, Biff12Out.encode(_.wideString(spelling)))
      out.record(585, Biff12Out.encode(p => { p.int(wire.size); p.bytes(wire.toArray) }))
      out.record(
        586,
        Biff12Out.encode(p => {
          p.short(if builtin then 1 else 0); p.int(scope.fold(0)(_ + 1)); p.byte(0)
        })
      )
      out.record(587)
  final case class Symbols(
    tabs: Vector[String],
    names: Vector[(String, Option[Int])],
    dde: Boolean = false
  ):
    lazy val exactItems: Map[String, Int] =
      if dde then names.zipWithIndex.reverseIterator.map((n, i) => n._1 -> (i + 1)).toMap
      else Map.empty
    lazy val byTab: Map[String, Int] =
      tabs.zipWithIndex.map((n, i) => n.toUpperCase(Locale.ROOT) -> i).toMap
    lazy val byName: Map[(String, Option[Int]), Int] = names.zipWithIndex.reverseIterator.map {
      case ((n, scope), i) => (n.toUpperCase(Locale.ROOT), scope) -> (i + 1)
    }.toMap

  /**
   * External qualifiers outside string literals and table selectors. An empty sheet name identifies
   * a workbook-level reference.
   */
  def qualifiers(expression: String): Set[(Int, String)] =
    val result = Set.newBuilder[(Int, String)]
    def capture(s: String): Unit =
      val end = s.indexOf(']')
      if s.startsWith("[") && end > 1 then
        s.slice(1, end).toIntOption.filter(_ > 0).foreach(n => result += ((n, s.drop(end + 1))))
    var i = 0
    while i < expression.length do
      val c = expression.charAt(i)
      if c == '"' || c == '\'' then
        val start = i; i += 1
        var closed = false
        while !closed && i < expression.length do
          if expression.charAt(i) == c then
            if i + 1 < expression.length && expression.charAt(i + 1) == c then i += 1
            else closed = true
          i += 1
        if closed && c == '\'' && i < expression.length && expression.charAt(i) == '!' then
          capture(expression.slice(start + 1, i - 1).replace("''", "'"))
      else if c == '[' then
        val start = i
        i = XlsbStructuredReference.end(expression, i).getOrElse(expression.length)
        if expression.slice(start + 1, i - 1).toIntOption.exists(_ > 0) then
          var j = i
          while j < expression.length && (expression.charAt(j).isLetterOrDigit || "_.".contains(
              expression.charAt(j)
            ))
          do j += 1
          if j < expression.length && expression.charAt(j) == '!' then {
            capture(expression.slice(start, j)); i = j + 1
          }
      else i += 1
    result.result()

  /**
   * Append any missing scope to its original external supplier. Earlier tokens keep their original
   * XTI and name IDs, including on sources with unused or partially cached links.
   */
  def ensureScopes(
    path: String,
    bytes: Array[Byte],
    book: XlsbParts.Book,
    requested: Set[(Int, String)],
    linked: Map[String, Symbols]
  ): XLResult[(Array[Byte], XlsbParts.Book)] =
    val suppliers = book.tables.suppliers.zipWithIndex.collect {
      case (XlsbFormulaTables.Supplier.External(id), i) => (id, i)
    }
    val existing = book.tables.xtis.toSet
    val missing = requested.toVector.sorted
      .flatMap { (ordinal, sheet) =>
        suppliers.lift(ordinal - 1).flatMap { (id, supplier) =>
          if sheet.isEmpty then Some(XlsbFormulaTables.Xti(supplier, -2, -2))
          else
            linked.get(id).flatMap { labels =>
              val ends = sheet.split(":", -1).toVector
              val indices = ends.map(n => labels.tabs.indexWhere(_.equalsIgnoreCase(n)))
              indices.headOption.flatMap(first =>
                indices.lastOption
                  .filter(last => indices.size <= 2 && first >= 0 && last >= first)
                  .map(last => XlsbFormulaTables.Xti(supplier, first, last))
              )
            }
        }
      }
      .distinct
      .filterNot(existing)
    def result(b: Array[Byte], v: XlsbParts.Book) =
      b -> v.copy(tables = v.tables.copy(linked = linked))
    if missing.isEmpty then Right(result(bytes, book))
    else
      for
        record <- Biff12.fold(path, bytes, 131, 132, Option.empty[Biff12.Record])((found, r) =>
          Right(if r.kind == 362 then Some(r) else found)
        )
        t <- record.toRight(XLError.ParseError(path, "missing external sheet index"))
        n <- t.int(0)
        _ <- Either.cond(n + missing.size < 65536, (), t.invalid("too many external sheet indices"))
        payload = Biff12Out.encode { p =>
          p.int(n + missing.size); p.bytes(t.payloadBytes.drop(4));
          missing.foreach(x => { p.int(x.supplier); p.int(x.first); p.int(x.last) })
        }
        updated = XlsbRecordEdits.replace(
          bytes,
          Vector(
            XlsbRecordEdits.Replacement(
              t.frameOffset,
              t.endOffset,
              Biff12Out.encode(_.record(362, payload))
            )
          )
        )
        parsed <- XlsbParts.workbook(path, updated, model = true)
      yield result(updated, parsed)

  private val externalErrors = XlsbFormula.errors.map(_.swap)
  private def quote(s: String) = "'" + s.replace("'", "''") + "'"
  private def unquote(s: String) = if s.length >= 2 && s.startsWith("'") && s.endsWith("'") then
    s.slice(1, s.length - 1).replace("''", "'")
  else s

  def encode(text: String, tabs: Vector[String]): Either[String, Vector[Byte]] = boundary:
    def bad(reason: String): Nothing = break(Left(reason))
    val input = text.stripPrefix("=")
    val errors = externalErrors
    if errors.contains(input) then break(Right(Vector(0x1c.toByte, errors(input).toByte)))
    var bang = -1; var quoted = false; var i = 0
    while i < input.length && bang < 0 do
      if input.charAt(i) == '\'' then
        if quoted && i + 1 < input.length && input.charAt(i + 1) == '\'' then i += 1
        else quoted = !quoted
      else if input.charAt(i) == '!' && !quoted then bang = i
      i += 1
    if bang < 1 then bad("external definition is not a sheet-qualified reference or error")
    val sheets = unquote(input.take(bang)).split(":", -1).toVector
    if sheets.size > 2 then bad("invalid external sheet range")
    val ids = sheets.map(s => tabs.indexWhere(_.equalsIgnoreCase(unquote(s))))
    if ids.exists(i => i < 0 || i > 32767) then
      bad("external definition references an unavailable sheet")
    val last = ids.lastOption.getOrElse(bad("missing external sheet"))
    if last < ids(0) then bad("reversed external sheet range")
    val address = input.drop(bang + 1)
    val fields = address.split(":", -1)
    if fields.length > 2 then bad("invalid external cell range")
    def cell(raw: String): (Int, Int) =
      val (clean, mode) = Anchor.parse(raw)
      val a = ARef.parse(clean).fold(bad, identity)
      if a.row.index0 < 0 || a.row.index0 > 65535 || a.col.index0 < 0 || a.col.index0 > 255 then
        bad("external name reference exceeds BIFF12's compact reference grid")
      val flags = mode match
        case Anchor.Relative => 0xc000;
        case Anchor.AbsCol => 0x8000;
        case Anchor.AbsRow => 0x4000;
        case Anchor.Absolute => 0
      (a.row.index0, a.col.index0 | flags)
    Right(Biff12Out.encode { p =>
      val area = fields.length == 2
      val dead = address == "#REF!" || address == "#REF!:#REF!"
      p.byte(if dead then (if area then 0x3d else 0x3c) else (if area then 0x3b else 0x3a))
      p.short(ids(0)); p.short(last)
      if dead then { p.int(0); if area then p.int(0) }
      else
        val (r, c) = cell(fields(0))
        if area then
          val (r2, c2) = cell(fields(1))
          if r2 < r || (c2 & 0x3fff) < (c & 0x3fff) then bad("reversed external name area")
          p.short(r); p.short(r2); p.short(c); p.short(c2)
        else { p.short(r); p.short(c) }
    }.toVector)

  def decode(bytes: Vector[Byte], tabs: Vector[String]): Either[String, Option[String]] = boundary:
    if bytes.isEmpty then break(Right(None))
    def bad(s: String): Nothing = break(Left(s))
    val b = ByteBuffer.wrap(bytes.toArray).order(ByteOrder.LITTLE_ENDIAN)
    def short(): Int =
      if b.remaining >= 2 then b.getShort() & 65535 else bad("truncated external reference")
    val code = b.get() & 255
    val text = if code == 0x1c then
      if b.remaining != 1 then bad("invalid external error")
      XlsbFormula.errors.getOrElse(b.get() & 255, bad("unknown external error"))
    else
      val area = code == 0x3b || code == 0x3d
      val dead = code == 0x3c || code == 0x3d
      if code != 0x3a && !area && !dead then bad(s"unsupported external name token $code")
      val first = short().toShort.toInt; val last = short().toShort.toInt
      if b.remaining != (if area then 8 else 4) then bad("invalid compact external reference size")
      val s = tabs.lift(first); val t = tabs.lift(last)
      val qualifier = for a <- s; b <- t yield quote(if a == b then a else a + ":" + b) + "!"
      if dead || first == -1 || last == -1 then qualifier.getOrElse("") + "#REF!"
      else
        val q = qualifier.getOrElse(bad("external name sheet index is unavailable"))
        def field(r: Int, c: Int): String =
          if (c & 0x3fff) > 255 then bad("invalid compact external column")
          (if (c & 0x4000) == 0 then "$" else "") + Column.from0(c & 0x3fff).toLetter +
            (if (c & 0x8000) == 0 then "$" else "") + (r + 1)
        val r = short()
        if area then {
          val r2 = short(); val c = short(); val c2 = short(); q + field(r, c) + ":" + field(r2, c2)
        } else q + field(r, short())
    Right(Some(text))

  /**
   * Return name plus a precise cross-format loss for an unrepresentable body. The name and scope
   * keep their source positions so formulas retain their binding under AllowLoss.
   */
  def fromXml(e: Elem, tabs: Vector[String]): XLResult[(Name, Option[String])] =
    val spelling = e.attribute("name").fold("")(_.text)
    val builtin = spelling.regionMatches(true, 0, "_xlnm.", 0, 6)
    val raw = if builtin then spelling.drop(6) else spelling
    val sheet = e.attribute("sheetId").map(_.text)
    val scope = sheet.flatMap(_.toIntOption)
    if raw.isEmpty || raw.length > 255 || sheet.isDefined && !scope.exists(tabs.indices.contains)
    then Left(XLError.InvalidWorkbook(s"invalid external defined name '$spelling' or scope"))
    else
      val text = e.attribute("refersTo").map(_.text).filter(_.nonEmpty)
      val encoded = text.fold[Either[String, Vector[Byte]]](Right(Vector.empty))(encode(_, tabs))
      Right(
        Name(raw, scope, builtin, text, encoded.getOrElse(Vector.empty)) ->
          encoded.left.toOption.map(reason => s"external defined name $spelling: $reason")
      )

  final class Reader(path: String):
    private var current = Option.empty[String]
    private var body = Option.empty[Vector[Byte]]
    private var properties = Option.empty[(Boolean, Option[Int])]
    private val completed = Vector.newBuilder[Name]
    private val losses = Vector.newBuilder[String]
    def records: Vector[Name] = completed.result()
    def unknown: Vector[String] = losses.result()
    def accept(r: Biff12.Record, tabs: Vector[String]): XLResult[Unit] = r.kind match
      case 577 if current.isEmpty =>
        r.string(0, 255)
          .flatMap(n =>
            Either.cond(n.nonEmpty, { current = Some(n); () }, r.invalid("empty external name"))
          )
      case 585 if current.nonEmpty && body.isEmpty && properties.isEmpty =>
        r.int(0)
          .flatMap(n =>
            Either.cond(
              n >= 0 && n == r.payloadSize - 4, {
                body = Some(r.payloadBytes.drop(4).toVector); ()
              },
              r.invalid("invalid external name formula length")
            )
          )
      case 586 if current.nonEmpty && properties.isEmpty =>
        for
          flags <- r.byte(0); sheet <- r.int(2); _ <- r.byte(6)
          _ <- Either.cond(
            sheet >= 0 && sheet <= tabs.size,
            (),
            r.invalid("invalid external defined-name scope")
          )
        yield
          // Aspose omits BrtSupNameFmla entirely for an undefined name. Keep its slot and
          // emit the canonical, zero-length BrtSupNameFmla when writing a new external part.
          if body.isEmpty then body = Some(Vector.empty)
          properties = Some(((flags & 1) != 0, Option.when(sheet > 0)(sheet - 1)))
      case 587 if current.nonEmpty && body.nonEmpty && properties.nonEmpty =>
        for
          n <- current.toRight(r.invalid("missing external name"));
          w <- body.toRight(r.invalid("missing external name formula"));
          p <- properties.toRight(r.invalid("missing external name properties"))
        yield
          val text = decode(w, tabs)
          text.left.foreach(reason => losses += s"external defined name $n: $reason")
          completed += Name(n, p._2, p._1, text.getOrElse(None), w); current = None; body = None;
          properties = None
      case _ => Left(r.invalid("misordered external defined name records"))
    def finish(): XLResult[Unit] =
      Either.cond(current.isEmpty, (), XLError.ParseError(path, "incomplete external defined name"))
