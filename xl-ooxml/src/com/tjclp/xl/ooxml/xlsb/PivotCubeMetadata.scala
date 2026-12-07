package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem

/** Ordered cube metadata in an external PivotCache; every index denotes its original slot. */
private[xlsb] object PivotCubeMetadata:
  private val names = Vector("cacheHierarchies", "kpis", "dimensions", "measureGroups", "maps")
  private val groups = Vector(195, 269, 273, 486, 488)
  private val entries = Vector(
    (197, 198, "cacheHierarchy"),
    (271, 272, "kpi"),
    (275, 276, "dimension"),
    (490, 491, "measureGroup"),
    (492, 493, "map")
  )
  val sections: Set[String] = names.toSet
  private val hierBools =
    Vector("measure", "set", "attribute", "measures", "oneField", "time", "keyAttribute")
  private val strings = Vector(
    "dimensionUniqueName",
    "defaultMemberUniqueName",
    "allUniqueName",
    "allCaption",
    "displayFolder",
    "measureGroup"
  )
  private val kpiStrings =
    Vector("displayFolder", "measureGroup", "parent", "goal", "status", "trend", "weight", "time")
  private val zeroOrOne = Vector("0", "1")

  def read(p: PivotPart)(s: p.Stream, fieldCount: Int): Vector[Elem] =
    import p.*
    def string(c: p.Cursor, k: String) = k -> c.wide()
    def boolAttr(v: Int, bit: Int) = zeroOrOne((v >>> bit) & 1)
    def hierarchy(c: p.Cursor): Elem =
      val bits = c.word(); val count = c.unsigned(); val parent = c.int(); val icon = c.unsigned();
      val opt = c.byte(); val dataType = c.word()
      val required = Vector(string(c, "uniqueName"), string(c, "caption"))
      val optional = strings.zipWithIndex.collect {
        case (k, i) if (opt & (1 << i)) != 0 => string(c, k)
      };
      c.end()
      val attrs = required ++ optional ++ flags(hierBools, bits) ++ Vector(
        "count" -> count,
        "iconSet" -> icon,
        "hidden" -> boolAttr(bits, 12)
      ) ++
        Option.when(parent != -1)("parentSet" -> parent.toString) ++ Option.when((bits & 128) != 0)(
          "memberValueDatatype" -> dataType.toString
        ) ++
        Option.when((bits & 256) != 0)("unbalanced" -> boolAttr(bits, 9)) ++ Option.when(
          (bits & 1024) != 0
        )("unbalancedGroup" -> boolAttr(bits, 11))
      val usage = Option.when(s.nextKind == 199) {
        val f = s.read(199); val size = f.int()
        if size < 0 || size > f.record.payloadSize / 4 || size > 16384 then
          fail("invalid cube hierarchy field count")
        val xs = Vector.fill(size) {
          val id = f.int();
          if id < -1 || id >= fieldCount then
            fail("unresolved cube hierarchy cache-field reference");
          xml("fieldUsage", Vector("x" -> id.toString))
        }
        f.end(); s.empty(200); xml("fieldsUsage", Vector("count" -> size.toString), xs)
      }
      xml("cacheHierarchy", attrs, usage.toList)
    names.indices.flatMap { i =>
      if s.nextKind != groups(i) then None
      else
        val h = s.read(groups(i)); val n = h.int(); h.end();
        if n < 0 || n > 1048576 then fail(s"invalid ${names(i)} count")
        val (start, end, tag) = entries(i)
        val members = Vector.fill(n) {
          val c = s.read(start)
          val e = i match
            case 0 => hierarchy(c)
            case 1 =>
              val mask = c.byte(); val items = Vector.newBuilder[(String, String)]
              items += string(c, "uniqueName"); items += string(c, "caption")
              kpiStrings.zipWithIndex.foreach { (k, j) =>
                if j == 3 then items += string(c, "value");
                if (mask & (1 << j)) != 0 then items += string(c, k)
              }
              c.end(); xml(tag, items.result())
            case 2 =>
              val m = c.byte();
              val a = Vector(
                "measure" -> boolAttr(m, 0),
                string(c, "name"),
                string(c, "uniqueName"),
                string(c, "caption")
              );
              c.end(); xml(tag, a)
            case 3 =>
              c.byte(); val a = Vector(string(c, "name"), string(c, "caption")); c.end();
              xml(tag, a)
            case _ =>
              val a = Vector("measureGroup" -> c.unsigned(), "dimension" -> c.unsigned()); c.end();
              xml(tag, a)
          s.empty(end); e
        }
        s.empty(groups(i) + 1); Some(xml(names(i), Vector("count" -> n.toString), members))
    }.toVector

  def write(p: PivotPart)(o: Biff12Out, root: Elem, fieldCount: Int): Unit =
    import p.*
    def emit(k: Int)(f: Biff12Out => Unit) = o.record(k, Biff12Out.encode(f))
    def present(e: Elem, k: String, i: Int) = if attr(e, k).isDefined then 1 << i else 0
    def bit(e: Elem, k: String, i: Int) = if bool(e, k) then 1 << i else 0
    def sized(e: Elem, tag: String) =
      check(e, Set("count"), Set(tag)); val v = children(e); count(e, v.size)
      if v.size > 1048576 then fail(s"too many ${e.label}")
      v
    val listed = children(root).filter(x => sections(x.label))
    if listed.map(_.label).distinct.size != listed.size then
      fail("duplicate pivot cube metadata collection")
    names.indices.foreach { i =>
      listed.find(_.label == names(i)).foreach { list =>
        val (start, end, tag) = entries(i); val values = sized(list, tag)
        emit(groups(i))(_.int(values.size));
        values.foreach { e =>
          i match
            case 0 =>
              check(
                e,
                hierBools.toSet ++ strings ++ Set(
                  "uniqueName",
                  "caption",
                  "parentSet",
                  "iconSet",
                  "count",
                  "hidden",
                  "memberValueDatatype",
                  "unbalanced",
                  "unbalancedGroup"
                ),
                Set("fieldsUsage")
              )
              emit(start) { c =>
                c.short(
                  mask(e, hierBools) | present(e, "memberValueDatatype", 7) | present(
                    e,
                    "unbalanced",
                    8
                  ) | bit(e, "unbalanced", 9) |
                    present(e, "unbalancedGroup", 10) | bit(e, "unbalancedGroup", 11) | bit(
                      e,
                      "hidden",
                      12
                    )
                )
                c.int(number(e, "count")); c.int(number(e, "parentSet", -1));
                c.int(number(e, "iconSet"))
                c.byte(strings.zipWithIndex.foldLeft(0) { case (v, (k, j)) =>
                  v | present(e, k, j)
                });
                c.short(number(e, "memberValueDatatype", max = 65535))
                c.wideString(required(e, "uniqueName")); c.wideString(required(e, "caption"));
                strings.foreach(k => attr(e, k).foreach(c.wideString))
              }
              val slots = children(e); if slots.size > 1 then fail("duplicate fieldsUsage")
              slots.foreach { u =>
                val xs = sized(u, "fieldUsage");
                if xs.size > 16384 then fail("too many cube field usages")
                emit(199) { a =>
                  a.int(xs.size);
                  xs.foreach { x =>
                    check(x, Set("x")); required(x, "x");
                    a.int(number(x, "x", -1, -1, fieldCount - 1))
                  }
                };
                o.record(200)
              }
            case 1 =>
              check(e, kpiStrings.toSet ++ Set("uniqueName", "caption", "value"))
              emit(start) { c =>
                c.byte(kpiStrings.zipWithIndex.foldLeft(0) { case (v, (k, j)) =>
                  v | present(e, k, j)
                })
                c.wideString(required(e, "uniqueName")); c.wideString(required(e, "caption"))
                kpiStrings.zipWithIndex.foreach { (k, j) =>
                  if j == 3 then c.wideString(required(e, "value"));
                  attr(e, k).foreach(c.wideString)
                }
              }
            case 2 =>
              check(e, Set("measure", "name", "uniqueName", "caption"));
              emit(start) { c =>
                c.byte(bit(e, "measure", 0));
                Vector("name", "uniqueName", "caption").foreach(k => c.wideString(required(e, k)))
              }
            case 3 =>
              check(e, Set("name", "caption"));
              emit(start) { c =>
                c.byte(0); c.wideString(required(e, "name")); c.wideString(required(e, "caption"))
              }
            case _ =>
              check(e, Set("measureGroup", "dimension"));
              emit(start) { c => c.int(number(e, "measureGroup")); c.int(number(e, "dimension")) }
          o.record(end)
        };
        o.record(groups(i) + 1)
      }
    }

  def validate(p: PivotPart, root: Elem): Unit =
    import p.*
    val all = children(root)
    if all.exists(e => sections(e.label)) then
      def entries(list: String) = all.find(_.label == list).fold(Vector.empty[Elem])(children)
      if !all.find(_.label == "cacheSource").flatMap(attr(_, "type")).contains("external") then
        fail("cube metadata requires an external pivot cache")
      val fields = entries("cacheFields"); val hierarchies = entries("cacheHierarchies")
      val dimensions = entries("dimensions"); val measures = entries("measureGroups")
      fields.foreach { f =>
        if hierarchies.nonEmpty && number(f, "hierarchy") >= hierarchies.size then
          fail("unresolved cache hierarchy for cube field")
        val mapping =
          children(f).filter(_.label == "mpMap").map(x => number(x, "v", 0, 0, fields.size - 1))
        children(f).find(_.label == "sharedItems").foreach { d =>
          children(d).foreach { item =>
            val props = children(item).filter(_.label == "x")
            if props.size > mapping.size then
              fail("cube item has more member properties than the field")
            props.zip(mapping).foreach { (prop, fieldId) =>
              val slot = number(prop, "v", 0, -1, Int.MaxValue)
              val capacity = children(fields(fieldId))
                .find(_.label == "sharedItems")
                .fold(0)(d => children(d).size)
              if slot >= capacity then fail("unresolved cube member-property item")
            }
          }
        }
      }
      hierarchies.foreach { h =>
        if attr(h, "parentSet").isDefined && number(
            h,
            "parentSet",
            0,
            0,
            Int.MaxValue
          ) >= hierarchies.size
        then fail("unresolved parent cube hierarchy")
      }
      entries("maps").foreach { m =>
        required(m, "dimension"); required(m, "measureGroup")
        if number(m, "dimension", 0, 0, Int.MaxValue) >= dimensions.size || number(
            m,
            "measureGroup",
            0,
            0,
            Int.MaxValue
          ) >= measures.size
        then fail("unresolved cube dimension/measure group mapping")
      }
