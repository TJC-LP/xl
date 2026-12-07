package com.tjclp.xl.ooxml.xlsb

import java.time.LocalDateTime
import scala.util.Try
import scala.xml.Elem

/**
 * Cache grouping relationships, grouping boundaries, source-item mappings and ordered group items.
 */
private[xlsb] object PivotCacheGroups:
  private val grouping =
    Vector("range", "seconds", "minutes", "hours", "days", "months", "quarters", "years")

  def read(p: PivotPart)(s: p.Stream, fields: Int, date: Double => String): Elem =
    import p.*
    val header = s.read(219)
    def index(k: String): Option[(String, String)] =
      val i = header.int()
      if i < -1 || i >= fields then fail(s"invalid grouping $k cache field index")
      Option.when(i >= 0)(k -> i.toString)
    val parent = index("par"); val base = index("base"); header.end()
    val rule = s.nextKind match
      case 223 =>
        val c = s.read(223); val mode = c.byte(); val bits = c.byte()
        val lo = c.double(); val hi = c.double(); val step = c.double(); c.end(); s.empty(224)
        if mode >= grouping.size || ((bits & 4) != 0) != (mode > 0) || hi < lo || step <= 0 ||
          mode > 0 && (step >= 32768 || step != math.floor(step))
        then fail("invalid pivot grouping range")
        val limits =
          if mode == 0 then Vector("startNum" -> lo.toString, "endNum" -> hi.toString)
          else Vector("startDate" -> date(lo), "endDate" -> date(hi))
        Some(
          xml(
            "rangePr",
            Vector(
              "groupBy" -> grouping(mode),
              "autoStart" -> (bits & 1).toString,
              "autoEnd" -> ((bits >>> 1) & 1).toString,
              "groupInterval" -> step.toString
            ) ++ limits
          )
        )
      case 225 =>
        val h = s.read(225); val count = h.int(); h.end()
        if count < 0 || count > 1048576 then fail("invalid discrete grouping count")
        val mapping = Vector.fill(count) {
          val c = s.read(26); val i = c.unsigned(); c.end(); xml("x", Vector("v" -> i))
        }
        s.empty(226); Some(xml("discretePr", Vector("count" -> count.toString), mapping))
      case _ => None
    val dict = Option.when(s.nextKind == 221) {
      val h = s.read(221); val n = h.int(); h.end()
      val values = PivotCacheItems.read(p)(s, n)
      s.empty(222); xml("groupItems", Vector("count" -> n.toString), values)
    }
    s.empty(220); xml("fieldGroup", parent.toList ++ base.toList, rule.toList ++ dict.toList)

  def write(p: PivotPart)(out: Biff12Out, g: Elem, n: Int, date1904: Boolean): Unit =
    import p.*
    def emit(k: Int)(f: Biff12Out => Unit) = out.record(k, Biff12Out.encode(f))
    check(g, Set("par", "base"), Set("rangePr", "discretePr", "groupItems"))
    emit(219) { c => c.int(number(g, "par", -1, 0, n - 1)); c.int(number(g, "base", -1, 0, n - 1)) }
    val cs = children(g)
    if cs.map(_.label).distinct.size != cs.size || cs
        .count(_.label != "groupItems") > 1 || cs.dropRight(1).exists(_.label == "groupItems")
    then fail("invalid pivot fieldGroup children")
    cs.foreach { r =>
      r.label match
        case "rangePr" =>
          val mode = grouping.indexOf(attr(r, "groupBy").getOrElse("range"))
          if mode < 0 then fail("unknown pivot grouping interval type")
          val bounds =
            if mode == 0 then Vector("startNum", "endNum") else Vector("startDate", "endDate")
          check(r, Set("autoStart", "autoEnd", "groupBy", "groupInterval") ++ bounds)
          def endpoint(k: String, automatic: Boolean): Double = attr(r, k) match
            case None if automatic => 0d
            case None => fail(s"missing grouping bound $k")
            case Some(v) if mode == 0 => decimal(r, k)
            case Some(v) =>
              Try(XlsbPivotCacheDefinition.serial(LocalDateTime.parse(v), date1904)).toOption
                .filter(x => x >= 0 && x < 2958466)
                .getOrElse(fail(s"invalid grouping date $k"))
          val autoStart = bool(r, "autoStart", true); val autoEnd = bool(r, "autoEnd", true)
          val lo = endpoint(bounds(0), autoStart); val hi = endpoint(bounds(1), autoEnd);
          val step = decimal(r, "groupInterval", 1)
          if hi < lo || step <= 0 || mode > 0 && (step >= 32768 || step != math.floor(step)) then
            fail("invalid pivot grouping bounds or interval")
          emit(223) { c =>
            c.byte(mode);
            c.byte(
              (if autoStart then 1 else 0) | (if autoEnd then 2 else 0) | (if mode > 0 then 4
                                                                           else 0)
            )
            c.double(lo); c.double(hi); c.double(step)
          };
          out.record(224)
        case "discretePr" =>
          check(r, Set("count"), Set("x")); val entries = children(r); count(r, entries.size)
          emit(225)(_.int(entries.size));
          entries.foreach { x =>
            check(x, Set("v")); required(x, "v"); emit(26)(_.int(number(x, "v")))
          };
          out.record(226)
        case "groupItems" =>
          check(r, Set("count"), XlsbPivotValues.tags.toSet - "x"); val entries = children(r);
          count(r, entries.size)
          emit(221)(_.int(entries.size)); PivotCacheItems.write(p)(out, entries); out.record(222)
        case _ => fail("unknown pivot grouping child")
    }
    out.record(220)

  /** Validate cache-field and item references only after all source dictionaries are available. */
  def validate(p: PivotPart, fields: Vector[Elem]): Unit =
    import p.*
    val parent = Array.fill(fields.size)(-1)
    fields.zipWithIndex.foreach { (field, i) =>
      children(field).find(_.label == "fieldGroup").foreach { g =>
        parent(i) = number(g, "par", -1, 0, fields.size - 1)
        val base = number(g, "base", -1, 0, fields.size - 1)
        if base >= 0 && !bool(fields(base), "databaseField", true) then
          fail("pivot grouping base is not a source field")
        val parts = children(g)
        parts.find(_.label == "discretePr").foreach { discrete =>
          if base < 0 then fail("discrete pivot grouping requires a base field")
          val dictionary =
            children(fields(base)).find(_.label == "sharedItems").fold(0)(e => children(e).size)
          val groupSize = parts.find(_.label == "groupItems").fold(0)(e => children(e).size)
          val entries = children(discrete)
          if entries.size != dictionary then
            fail("discrete pivot grouping count does not match base dictionary")
          entries.foreach { x =>
            val v = number(x, "v", -1);
            if v < 0 || v >= groupSize then fail("unresolved pivot grouping item index")
          }
        }
      }
    }
    val state = Array.fill(fields.size)(0)
    fields.indices.foreach { i =>
      var at = i
      while at >= 0 && state(at) == 0 do { state(at) = 1; at = parent(at) }
      if at >= 0 && state(at) == 1 then fail("cyclic pivot grouping parents")
      at = i; while at >= 0 && state(at) == 1 do { state(at) = 2; at = parent(at) }
    }
