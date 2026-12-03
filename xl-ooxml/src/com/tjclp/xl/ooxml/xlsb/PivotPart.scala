package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, NamespaceBinding, PrefixedAttribute}
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Checked scalar fields shared by native PivotCache and PivotTable package parts. */
private[xlsb] final class PivotPart(path: String, stop: XLError => Nothing):
  def fail(message: String): Nothing = stop(XLError.ParseError(path, message))
  def get[A](result: XLResult[A]): A = result.fold(stop, identity)
  def children(e: Elem): Vector[Elem] = e.child.collect { case x: Elem => x }.toVector
  def check(e: Elem, attributes: Set[String], tags: Set[String] = Set.empty): Unit =
    val unknown = e.attributes.asAttrMap.keySet -- attributes
    val extra = children(e).map(_.label).filterNot(tags)
    if unknown.nonEmpty || extra.nonEmpty then
      fail(s"unsupported ${e.label} ${(unknown ++ extra).toVector.sorted.mkString(", ")}")
  def attr(e: Elem, k: String): Option[String] = e.attribute(k).map(_.text)
  def required(e: Elem, k: String): String = attr(e, k).getOrElse(fail(s"missing ${e.label} $k"))
  def number(e: Elem, k: String, default: Int = 0, min: Long = 0, max: Long = 0xffffffffL): Int =
    attr(e, k)
      .map(s =>
        s.toLongOption
          .filter(v => v >= min && v <= max)
          .map(_.toInt)
          .getOrElse(fail(s"invalid ${e.label} $k"))
      )
      .getOrElse(default)
  def decimal(e: Elem, k: String, default: Double = 0.0): Double = attr(e, k)
    .map(_.toDoubleOption.filter(_.isFinite).getOrElse(fail(s"invalid ${e.label} $k")))
    .getOrElse(default)
  def bool(e: Elem, k: String, default: Boolean = false): Boolean = attr(e, k) match
    case None => default
    case Some("1" | "true") => true
    case Some("0" | "false") => false
    case _ => fail(s"invalid ${e.label} $k")
  def mask(e: Elem, names: Vector[String], default: Int = 0): Int = names.zipWithIndex.foldLeft(0) {
    case (value, (name, i)) =>
      if name.nonEmpty && bool(e, name, (default & (1 << i)) != 0) then value | (1 << i) else value
  }
  def flags(names: Vector[String], bits: Int): Vector[(String, String)] =
    names.zipWithIndex.map((n, i) => n -> ((bits >>> i) & 1).toString)
  def xml(
    tag: String,
    attrs: Seq[(String, String)] = Seq.empty,
    child: Seq[Elem] = Seq.empty
  ): Elem =
    XmlUtil.elem(tag, attrs*)(child*)
  def withId(e: Elem, rid: Option[String]): Elem = rid.fold(e)(id =>
    e.copy(
      scope = NamespaceBinding("r", XmlUtil.nsRelationships, e.scope),
      attributes = PrefixedAttribute("r", "id", id, e.attributes)
    )
  )
  def rid(e: Elem): Option[String] = e.attribute(XmlUtil.nsRelationships, "id").map(_.text)
  def range(text: String): CellRange = CellRange.parse(text).fold(fail, identity)
  def withRevision(root: Elem, id: Option[XlsbStyleUids.Uid]): Elem = id.fold(root) { value =>
    val tagged = XlsbStyleUids.attach(root, Some(value))
    tagged.copy(
      scope = NamespaceBinding(
        "mc",
        "http://schemas.openxmlformats.org/markup-compatibility/2006",
        tagged.scope
      ),
      attributes = PrefixedAttribute("mc", "Ignorable", "xr", tagged.attributes)
    )
  }
  def putRange(o: Biff12Out, range: CellRange): Unit =
    o.int(range.rowStart.index0); o.int(range.rowEnd.index0); o.int(range.colStart.index0);
    o.int(range.colEnd.index0)
  def count(e: Elem, n: Int): Unit =
    if number(e, "count", n) != n then fail(s"${e.label} count mismatch")

  final class Cursor(val record: Biff12.Record):
    var offset = 0
    def byte(): Int = { val v = get(record.byte(offset)); offset += 1; v }
    def word(): Int = byte() | (byte() << 8)
    def int(): Int = { val v = get(record.int(offset)); offset += 4; v }
    def unsigned(): String = java.lang.Integer.toUnsignedString(int())
    def double(): Double =
      val v = get(record.double(offset)); offset += 8
      if !v.isFinite then stop(record.invalid("non-finite pivot value"))
      v
    def wide(max: Int = 32767): String = {
      val v = get(record.string(offset, max)); offset += 4 + 2 * v.length; v
    }
    def coordinates(): String =
      val r1 = int(); val r2 = int(); val c1 = int(); val c2 = int()
      if r1 < 0 || r2 < r1 || r2 >= 1048576 || c1 < 0 || c2 < c1 || c2 >= 16384 then
        stop(record.invalid("invalid pivot range"))
      CellRange(ARef.from0(c1, r1), ARef.from0(c2, r2)).toA1
    def end(): Unit =
      if offset != record.payloadSize then stop(record.invalid("unexpected pivot record length"))

  final class Stream(data: Array[Byte]):
    private val records = get(
      Biff12.foldFrames(path, data, Vector.empty[Biff12.Record])((v, r) => Right(v :+ r))
    )
    private var i = 0
    def revisionUid(): Option[XlsbStyleUids.Uid] = Option.when(nextKind == 37) {
      val start = read(37).record
      if !Biff12.pivotRevisionSelector(get(Biff12.readExtension(start))) then
        fail("unsupported pivot root extension")
      val id = get(XlsbStyleUids.text(read(3072).record))
      empty(38)
      XlsbStyleUids.Uid(start.frameOffset, id)
    }
    def nextKind: Int = records.lift(i).fold(-1)(_.kind)
    def read(kind: Int): Cursor =
      val r = records.lift(i).getOrElse(fail(s"missing pivot record $kind"))
      if r.kind != kind then stop(r.invalid(s"expected pivot record $kind"))
      i += 1; new Cursor(r)
    def empty(k: Int): Unit = read(k).end()
    def eof(): Unit = if nextKind != -1 then fail(s"unexpected pivot record $nextKind")
