package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem

/** A pivot report area selects a field/axis and ordered sets of matching pivot items. */
private[xlsb] object PivotAreas:
  private val kinds = Vector("none", "normal", "data", "all", "origin", "button", "topEnd")
  private val axes = Map(1 -> "axisRow", 2 -> "axisCol", 4 -> "axisPage", 8 -> "axisValues")
  private val areaBits =
    Vector("dataOnly", "labelOnly", "grandRow", "grandCol", "cacheIndex", "outline")
  private val totals = Vector(
    "defaultSubtotal",
    "sumSubtotal",
    "countASubtotal",
    "avgSubtotal",
    "maxSubtotal",
    "minSubtotal",
    "productSubtotal",
    "countSubtotal",
    "stdDevSubtotal",
    "stdDevPSubtotal",
    "varSubtotal",
    "varPSubtotal"
  )

  def read(p: PivotPart)(s: p.Stream): Elem =
    import p.*
    val c = s.read(247)
    val field = c.int();
    val typ = kinds.lift(c.byte()).getOrElse(fail("unsupported pivot area type"))
    val bits = c.byte(); val pos = c.word(); val axis = pos & 15
    if axis != 0 && !axes.contains(axis) then fail("invalid pivot area axis")
    val offset = Option.when((bits & 64) != 0)("offset" -> c.coordinates()); c.end()
    val refs = Option.when(s.nextKind == 249) {
      val header = s.read(249); val n = header.int(); header.end();
      if n < 0 || n > 16384 then fail("invalid pivot area reference count")
      val rows = Vector.fill(n) {
        val r = s.read(251); val fld = r.unsigned(); val size = r.int(); val selections = r.word();
        val f = r.byte(); r.end()
        if size < 0 || size > 1048576 then fail("invalid pivot area item count")
        // SpreadsheetML does not carry a separate data-item flag beside the subtotal choices.
        val subtotalMask = (selections >>> 1) & 0xfff
        val dataSelected = (selections & 1) != 0
        if dataSelected != (subtotalMask == 0) then
          fail("pivot area combines unrepresentable data/subtotal selections")
        if (f & 6) != 0 then fail("unsupported relative pivot-area reference")
        val items = Vector.fill(size) {
          val a = s.read(382); val v = a.unsigned(); a.end(); s.empty(383);
          xml("x", Vector("v" -> v))
        }
        s.empty(252)
        xml(
          "reference",
          Vector("field" -> fld, "count" -> size.toString, "selected" -> (f & 1).toString) ++ flags(
            totals,
            subtotalMask
          ),
          items
        )
      }
      s.empty(250); xml("references", Vector("count" -> n.toString), rows)
    }
    s.empty(248)
    val attrs = Vector(
      "type" -> typ,
      "fieldPosition" -> ((pos >>> 4) & 255).toString,
      "collapsedLevelsAreSubtotals" -> ((bits >>> 7) & 1).toString
    ) ++
      flags(areaBits, bits) ++ Option
        .when(field != -1)("field" -> field.toString) ++ axes.get(axis).map("axis" -> _) ++ offset
    xml("pivotArea", attrs, refs.toList)

  def write(p: PivotPart)(out: Biff12Out, a: Elem): Unit =
    import p.*
    def emit(k: Int)(f: Biff12Out => Unit) = out.record(k, Biff12Out.encode(f))
    check(
      a,
      areaBits.toSet ++ Set(
        "type",
        "field",
        "axis",
        "offset",
        "fieldPosition",
        "collapsedLevelsAreSubtotals"
      ),
      Set("references")
    )
    val typ = attr(a, "type").fold(1)(s => kinds.indexOf(if s == "topRight" then "topEnd" else s))
    if typ < 0 then fail("unknown pivot area type")
    val axis = attr(a, "axis").fold(0)(s =>
      axes.find(_._2 == s).map(_._1).getOrElse(fail("invalid pivot area axis"))
    )
    val loc = attr(a, "offset").map(range)
    emit(247) { c =>
      c.int(number(a, "field", -1, Int.MinValue, Int.MaxValue)); c.byte(typ)
      c.byte(
        mask(a, areaBits, 33) | (if loc.nonEmpty then 64
                                 else
                                   0) | (if bool(a, "collapsedLevelsAreSubtotals") then 128 else 0)
      )
      c.short(axis | (number(a, "fieldPosition", max = 255) << 4)); loc.foreach(putRange(c, _))
    }
    val lists = children(a);
    if lists.size > 1 then fail("duplicate pivot area reference collection")
    lists.foreach { xs =>
      check(xs, Set("count"), Set("reference")); val rows = children(xs); count(xs, rows.size)
      if rows.size > 16384 then fail("invalid pivot area reference count")
      emit(249)(_.int(rows.size));
      rows.foreach { r =>
        check(
          r,
          totals.toSet ++ Set("field", "count", "selected", "byPosition", "relative"),
          Set("x")
        )
        if bool(r, "byPosition") || bool(r, "relative") then
          fail("unmodeled positional or relative pivot rule reference")
        val items = children(r); count(r, items.size);
        if items.size > 1048576 then fail("invalid pivot area item count")
        val maskValue = mask(r, totals)
        emit(251) { c =>
          c.int(number(r, "field", -1)); c.int(items.size);
          c.short((maskValue << 1) | (if maskValue == 0 then 1 else 0));
          c.byte(if bool(r, "selected", true) then 1 else 0)
        }
        items.foreach { x =>
          check(x, Set("v")); emit(382)(_.int(number(x, "v"))); out.record(383)
        };
        out.record(252)
      };
      out.record(250)
    };
    out.record(248)

  def charts(p: PivotPart)(s: p.Stream): Elem =
    import p.*
    val h = s.read(483); val n = h.int(); h.end();
    if n < 1 || n > 1048576 then fail("invalid pivot chart format count")
    val regions = Vector.fill(n) {
      val c = s.read(481); val id = c.unsigned(); val format = c.unsigned(); val series = c.int();
      c.end()
      if series != 0 && series != 1 then fail("invalid pivot chart series flag")
      val area = read(p)(s); s.empty(482);
      xml(
        "chartFormat",
        Vector("chart" -> id, "format" -> format, "series" -> series.toString),
        Vector(area)
      )
    }
    s.empty(484); xml("chartFormats", Vector("count" -> n.toString), regions)

  def writeCharts(p: PivotPart)(o: Biff12Out, list: Elem): Unit =
    import p.*
    check(list, Set("count"), Set("chartFormat")); val formats = children(list);
    count(list, formats.size)
    if formats.isEmpty || formats.size > 1048576 then fail("invalid pivot chart format count")
    o.record(483, Biff12Out.encode(_.int(formats.size)));
    formats.foreach { r =>
      check(r, Set("chart", "format", "series"), Set("pivotArea")); required(r, "chart");
      required(r, "format")
      o.record(
        481,
        Biff12Out.encode(c => {
          c.int(number(r, "chart")); c.int(number(r, "format"));
          c.int(if bool(r, "series") then 1 else 0)
        })
      )
      children(r) match
        case Vector(a) => write(p)(o, a)
        case _ => fail("expected one pivot chart format area")
      o.record(482)
    };
    o.record(484)

  def formats(p: PivotPart)(s: p.Stream): Elem =
    import p.*
    val h = s.read(305); val n = h.int(); h.end();
    if n < 1 || n > 1048576 then fail("invalid pivot cell-format count")
    val rules = Vector.fill(n) {
      val r = s.read(303); val action = r.word(); val id = r.int(); r.end()
      if action > 1 || action == 0 && id != -1 then fail("invalid pivot format action or dxfId")
      val a = read(p)(s); s.empty(304)
      xml(
        "format",
        Vector("action" -> (if action == 0 then "blank" else "formatting")) ++ Option.when(
          id != -1
        )("dxfId" -> java.lang.Integer.toUnsignedString(id)),
        Vector(a)
      )
    };
    s.empty(306); xml("formats", Vector("count" -> n.toString), rules)

  def writeFormats(p: PivotPart)(o: Biff12Out, list: Elem): Unit =
    import p.*
    check(list, Set("count"), Set("format")); val fs = children(list); count(list, fs.size)
    if fs.isEmpty || fs.size > 1048576 then fail("invalid pivot cell-format count")
    o.record(305, Biff12Out.encode(_.int(fs.size)));
    fs.foreach { f =>
      check(f, Set("action", "dxfId"), Set("pivotArea"))
      val action = attr(f, "action").getOrElse("formatting") match
        case "formatting" => 1
        case "blank" => 0
        case _ => fail("unsupported pivot cell-format action")
      val id = number(f, "dxfId", -1)
      if action == 0 && id != -1 then
        fail("clearing pivot formatting cannot specify a differential style")
      o.record(303, Biff12Out.encode(p => { p.short(action); p.int(id) }));
      children(f) match
        case Vector(a) => write(p)(o, a)
        case _ => fail("expected one pivot cell format area")
      o.record(304)
    };
    o.record(306)
