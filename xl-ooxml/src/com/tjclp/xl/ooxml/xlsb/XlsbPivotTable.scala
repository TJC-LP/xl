package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, TopScope}
import com.tjclp.xl.error.XLResult

/**
 * MS-XLSB §2.1.7.40 classic PivotTable axes, fields, layout, result lines, data and page fields.
 */
private[xl] object XlsbPivotTable:
  private val itemTypes = Vector(
    "data",
    "default",
    "sum",
    "countA",
    "avg",
    "max",
    "min",
    "product",
    "count",
    "stdDev",
    "stdDevP",
    "var",
    "varP",
    "grand",
    "blank"
  )
  private val totals = Vector(
    "sum",
    "count",
    "average",
    "max",
    "min",
    "product",
    "countNums",
    "stdDev",
    "stdDevp",
    "var",
    "varp"
  )
  private val displays = Vector(
    "normal",
    "difference",
    "percent",
    "percentDiff",
    "runTotal",
    "percentOfRow",
    "percentOfCol",
    "percentOfTotal",
    "index"
  )
  private val styleFlags =
    Vector("showLastColumn", "showRowStripes", "showColStripes", "showRowHeaders", "showColHeaders")
  private val fieldUri14 = "{2946ED86-A175-432A-8AC1-64E0C546D7DE}"
  private val uri14 = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"
  private val uri16 = "{747A6164-185A-40DC-8AA5-F01512510D54}"
  private val ns14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val ns16 = "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout"
  private val e16 =
    Vector("EnabledSubtotalsDefault", "SubtotalsOnTopDefault", "InsertBlankRowDefault")
  private val e14 = Vector(
    "fillDownLabelsDefault",
    "visualTotalsForSets",
    "enableEdit",
    "autoApply",
    "hideValuesRow",
    "calculatedMembersInFilters"
  )
  private val alloc =
    Vector("equalAllocation", "equalIncrement", "weightedAllocation", "weightedIncrement")

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[(Elem, Vector[String])] = boundary:
    val p = new PivotPart(path, e => break(Left(e)))
    import p.*
    val props = new PivotViewProperties(p); val s = new Stream(bytes)
    val notes = Vector.newBuilder[String]
    val uid = s.revisionUid()
    val root = props.readView(s.read(280))
    def enumValue(choices: Vector[String], id: Int): String =
      choices.lift(id).getOrElse(fail(s"unknown pivot enumeration $id"))
    def items(tag: String, start: Int, end: Int)(entry: => Elem): Elem =
      val h = s.read(start); val count = h.int(); h.end()
      if count < 0 || count > 1048576 then fail(s"invalid $tag count")
      val members = Vector.fill(count)(entry); s.empty(end)
      xml(tag, Vector("count" -> count.toString), members)
    def layout(): Elem =
      val c = s.read(314); val ref = c.coordinates(); val r = range(ref)
      val v = Vector(
        "firstHeaderRow" -> (c.int() - r.rowStart.index0).toString,
        "firstDataRow" -> (c.int() - r.rowStart.index0).toString,
        "firstDataCol" -> (c.int() - r.colStart.index0).toString,
        "rowPageCount" -> c.unsigned(),
        "colPageCount" -> c.unsigned()
      )
      c.end(); s.empty(313); xml("location", Vector("ref" -> ref) ++ v)
    def fieldItem(): Elem =
      val c = s.read(282); val t = enumValue(itemTypes, c.byte()); val b = c.word(); val x = c.int()
      val caption = Option.when((b & 16) != 0)("n" -> c.wide()); c.end(); s.empty(281)
      xml(
        "item",
        Vector(
          "t" -> t,
          "h" -> (b & 1).toString,
          "sd" -> (1 - ((b >>> 1) & 1)).toString,
          "f" -> ((b >>> 2) & 1).toString,
          "m" -> ((b >>> 3) & 1).toString,
          "d" -> ((b >>> 5) & 1).toString,
          "c" -> ((b >>> 6) & 1).toString,
          "e" -> (1 - ((b >>> 7) & 1)).toString,
          "s" -> ((b >>> 8) & 1).toString
        ) ++ Option.when(x >= 0)("x" -> x.toString) ++ caption
      )
    // Consume nested extension frames directly from the pivot stream without buffering their payloads.
    @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
    def field(): Elem =
      val e = props.readField(s.read(285));
      val members = Vector.newBuilder[Elem]
      if s.nextKind == 283 then members += items("items", 283, 284)(fieldItem())
      if s.nextKind == 459 then
        s.empty(459)
        members += xml("autoSortScope", child = Vector(PivotAreas.read(p)(s)))
        s.empty(460)
      val extensions = Vector.newBuilder[Elem]
      while s.nextKind == 35 do
        val selector = get(Biff12.readExtension(s.read(35).record))
        if selector.includesExcel && s.nextKind == 1061 then
          val c = s.read(1061)
          if c.int() != 0 then fail("unsupported pivot field extension header")
          val fill = c.int()
          val ignore = c.int()
          c.end()
          if (fill & ~1) != 0 || (ignore & ~1) != 0 then fail("invalid pivot field extension flags")
          val node = xml(
            "pivotField",
            Vector("fillDownLabels" -> fill.toString, "ignore" -> ignore.toString)
          )
            .copy(prefix = "x14", scope = NamespaceBinding("x14", ns14, TopScope))
          extensions += xml("ext", Vector("uri" -> fieldUri14), Vector(node))
        else
          notes += s"untranslated pivot field extension record ${s.nextKind}"
          var depth = 0
          while s.nextKind != 36 || depth > 0 do
            val k = s.nextKind
            if k < 0 then fail("unterminated pivot field extension")
            if k == 35 then depth += 1 else if k == 36 then depth -= 1
            s.read(k)
        s.empty(36)
      val ext = extensions.result()
      if ext.nonEmpty then members += xml("extLst", child = ext)
      s.empty(286); e.copy(child = members.result())
    def axis(tag: String, id: Int): Elem =
      val c = s.read(id); val n = c.int()
      if n < 0 || n > 16384 then fail("invalid pivot axis field count")
      val members = Vector.fill(n)(xml("field", Vector("x" -> c.int().toString))); c.end();
      s.empty(id + 1)
      xml(tag, Vector("count" -> n.toString), members)
    def line(): Elem =
      val c = s.read(297); val repeat = c.word(); val t = enumValue(itemTypes, c.byte()); c.byte();
      val n = c.int(); val i = c.unsigned(); c.end()
      if n < 0 || n > 16384 then fail("invalid pivot line vector count")
      val values = if s.nextKind == 388 then
        val l = s.read(388); val vs = Vector.fill(n)(xml("x", Vector("v" -> l.int().toString)));
        l.end(); s.empty(389); vs
      else if n == 0 then Vector.empty
      else fail("missing pivot line vector")
      s.empty(298); xml("i", Vector("r" -> repeat.toString, "t" -> t, "i" -> i), values)
    def data(): Elem =
      val c = s.read(293); val f = c.unsigned(); val sub = enumValue(totals, c.int());
      val show = enumValue(displays, c.int()); val base = c.int(); val item = c.unsigned();
      val fmt = c.unsigned()
      val n = Option.when(c.byte() != 0)("name" -> c.wide()); c.end(); s.empty(294)
      xml(
        "dataField",
        Vector(
          "fld" -> f,
          "subtotal" -> sub,
          "showDataAs" -> show,
          "baseField" -> base.toString,
          "baseItem" -> item,
          "numFmtId" -> fmt
        ) ++ n
      )
    def page(): Elem =
      val c = s.read(289); val f = c.int(); val item = c.int(); val h = c.int(); val b = c.byte()
      val n = Option.when((b & 1) != 0)("name" -> c.wide());
      val cap = Option.when((b & 2) != 0)("cap" -> c.wide()); c.end(); s.empty(290)
      xml(
        "pageField",
        Vector("fld" -> f.toString) ++ Option.when(item != 0x1000fe)(
          "item" -> item.toString
        ) ++ Vector("hier" -> h.toString) ++ n ++ cap
      )
    def ext(): Option[Elem] =
      val start = s.read(35); val version = start.int(); start.end()
      def inner(v: Elem, uri: String) = xml("ext", Vector("uri" -> uri), Vector(v))
      val result = s.nextKind match
        case 1062 =>
          val c = s.read(1062); if c.int() != 0 then fail("unsupported pivot extension header")
          val bits = c.byte() ^ 16; val method = enumValue(alloc, c.int())
          def nullable(k: String): Option[(String, String)] =
            if get(c.record.int(c.offset)) == -1 then { c.int(); None }
            else Some(k -> c.wide(65535))
          val captions = Vector("altText", "altTextSummary", "weightExpression").flatMap(k =>
            nullable(k).toList
          );
          c.end(); s.empty(1063)
          Some(
            inner(
              xml(
                "pivotTableDefinition",
                flags(e14, bits) ++ Vector("allocationMethod" -> method) ++ captions
              ).copy(prefix = "x14", scope = NamespaceBinding("x14", ns14, TopScope)),
              uri14
            )
          )
        case 1064 | 5000 if s.nextKind == 1064 || version == 0x1103 =>
          // The published BrtBeginSXView16 uses FRTBlank and three packed flags.
          // Excel 16.0300 Desktop and Online emit a 0x1103 FRT with one BOOL8 per flag.
          val kind = s.nextKind
          val c = s.read(kind)
          val bits = if kind == 1064 then
            if c.int() != 0 then fail("unsupported pivot layout extension header")
            c.byte()
          else
            e16.indices.foldLeft(0) { (mask, bit) =>
              val v = c.byte(); if v > 1 then fail("invalid pivot default layout Boolean")
              mask | (v << bit)
            }
          c.end(); s.empty(kind + 1)
          Some(
            inner(
              xml("pivotTableDefinition16", flags(e16, bits))
                .copy(prefix = "xpdl", scope = NamespaceBinding("xpdl", ns16, TopScope)),
              uri16
            )
          )
        case other =>
          notes += s"untranslated pivot extension record $other"
          var depth = 0
          while s.nextKind != 36 || depth > 0 do
            val k = s.nextKind; if k < 0 then fail("unterminated pivot extension")
            if k == 35 then depth += 1 else if k == 36 then depth -= 1
            s.read(k)
          None
      s.empty(36); result
    val members = Vector.newBuilder[Elem]; val extNodes = Vector.newBuilder[Elem]
    members += layout()
    while s.nextKind != 315 do
      s.nextKind match
        case 305 => members += PivotAreas.formats(p)(s)
        case 483 => members += PivotAreas.charts(p)(s)
        case 316 | 320 | 322 => members += PivotCubeAxes.read(p)(s)
        case 287 => members += items("pivotFields", 287, 288)(field())
        case 309 => members += axis("rowFields", 309)
        case 311 => members += axis("colFields", 311)
        case 299 => members += items("rowItems", 299, 300)(line())
        case 301 => members += items("colItems", 301, 302)(line())
        case 291 => members += items("pageFields", 291, 292)(page())
        case 295 => members += items("dataFields", 295, 296)(data())
        case 513 =>
          val c = s.read(513); val f = c.word();
          val name = if get(c.record.int(c.offset)) == -1 then { c.int(); None }
          else Some("name" -> c.wide());
          c.end()
          // Bit zero is ignored in a PivotTable; it designates the first column of a ListObject.
          members += xml("pivotTableStyleInfo", flags(styleFlags, f >>> 1) ++ name)
        case 35 => ext().foreach(extNodes += _)
        case k => fail(s"unsupported pivot table record $k")
    s.empty(315); s.eof(); val ex = extNodes.result()
    if ex.nonEmpty then members += xml("extLst", child = ex)
    Right(
      p.withRevision(
        root.copy(
          scope =
            (<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>).scope,
          child = members.result()
        ),
        uid
      ) -> notes.result()
    )

  def binary(path: String, root: Elem): XLResult[(Array[Byte], Vector[String])] = boundary:
    val p = new PivotPart(path, e => break(Left(e)))
    import p.*
    val props = new PivotViewProperties(p); val notes = Vector.newBuilder[String]
    val sections = Set(
      "location",
      "pivotFields",
      "rowFields",
      "rowItems",
      "colFields",
      "colItems",
      "pageFields",
      "dataFields",
      "formats",
      "chartFormats",
      "pivotTableStyleInfo",
      "extLst"
    )
    val availableSections = sections ++ PivotCubeAxes.tags
    val namespaced = root.attributes.asAttrMap.keySet.filter { k =>
      k.contains(':') && ((k
        .endsWith(":uid") && root.getNamespace(k.takeWhile(_ != ':')) == XlsbStyleUids.ns) ||
        (k.endsWith(":Ignorable") && root.getNamespace(
          k.takeWhile(_ != ':')
        ) == "http://schemas.openxmlformats.org/markup-compatibility/2006"))
    }
    if root.label != "pivotTableDefinition" then fail("unexpected pivot table element")
    check(root, props.viewAttrs ++ namespaced, availableSections)
    val all = children(root)
    if !all.headOption.exists(_.label == "location") || all.map(_.label).distinct.size != all.size
    then fail("invalid pivot table sections")
    def choice(e: Elem, k: String, opts: Vector[String], default: Int = 0): Int =
      val i = attr(e, k).fold(default)(opts.indexOf(_));
      if i < 0 then fail(s"unsupported pivot $k"); i
    def bit(e: Elem, k: String): Int = if attr(e, k).nonEmpty then 1 else 0
    def limited(n: Int): Unit = if n > 1048576 then fail("too many pivot table entries")
    val result = Biff12Out.encode { out =>
      def emit(k: Int)(f: Biff12Out => Unit) = out.record(k, Biff12Out.encode(f))
      def block(e: Elem, tag: String, k: Int, end: Int)(f: Elem => Unit): Unit =
        check(e, Set("count"), Set(tag)); val values = children(e); limited(values.size);
        count(e, values.size)
        emit(k)(_.int(values.size)); values.foreach(f); out.record(end)
      out.bytes(get(XlsbStyleUids.prefix(root))); emit(280)(props.writeView(root, _))
      def field(e: Elem): Unit =
        check(e, props.fieldAttrs, Set("items", "autoSortScope", "extLst"));
        emit(285)(props.writeField(e, _))
        children(e).filter(_.label == "items").foreach { list =>
          block(list, "item", 283, 284) { v =>
            check(v, Set("t", "h", "sd", "f", "m", "n", "d", "e", "c", "s", "x"))
            val mask = (if bool(v, "h") then 1
                        else 0) | (if bool(v, "sd", true) then 0
                                   else 2) | (if bool(v, "f") then 4
                                              else 0) | (if bool(v, "m") then 8 else 0) | (bit(
              v,
              "n"
            ) << 4) | (if bool(v, "d") then 32
                       else 0) | (if bool(v, "c") then 64
                                  else 0) | (if !bool(v, "e", true) then 128
                                             else 0) | (if bool(v, "s") then 256 else 0)
            emit(282) { c =>
              c.byte(choice(v, "t", itemTypes)); c.short(mask); c.int(number(v, "x", -1));
              attr(v, "n").foreach(c.wideString)
            };
            out.record(281)
          }
        };
        children(e).filter(_.label == "autoSortScope").foreach { scope =>
          check(scope, Set.empty, Set("pivotArea"))
          children(scope) match
            case Vector(area) =>
              out.record(459); PivotAreas.write(p)(out, area); out.record(460)
            case _ => fail("expected one pivot area in autoSortScope")
        }
        children(e).filter(_.label == "extLst").foreach { list =>
          check(list, Set.empty, Set("ext"))
          children(list).foreach { ext =>
            val uri = required(ext, "uri")
            children(ext) match
              case Vector(v)
                  if uri.equalsIgnoreCase(
                    fieldUri14
                  ) && v.namespace == ns14 && v.label == "pivotField" =>
                check(v, Set("fillDownLabels", "ignore"))
                emit(35)(_.int(0xe02))
                emit(1061)(p => {
                  p.int(0); p.int(if bool(v, "fillDownLabels") then 1 else 0);
                  p.int(if bool(v, "ignore") then 1 else 0)
                })
                out.record(36)
              case _ => notes += s"untranslated pivot field extension $uri"
          }
        }
        out.record(286)
      def axis(e: Elem, id: Int): Unit =
        check(e, Set("count"), Set("field")); val vs = children(e); count(e, vs.size)
        emit(id) { c =>
          c.int(vs.size);
          vs.foreach { v => check(v, Set("x")); c.int(number(v, "x", min = -2, max = 16383)) }
        };
        out.record(id + 1)
      def line(e: Elem): Unit =
        check(e, Set("t", "r", "i"), Set("x")); val vs = children(e);
        if vs.size > 16384 then fail("too many pivot line entries")
        emit(297) { c =>
          c.short(number(e, "r", max = 65535)); c.byte(choice(e, "t", itemTypes)); c.byte(0);
          c.int(vs.size); c.int(number(e, "i"))
        }
        if vs.nonEmpty then {
          emit(388) { c =>
            vs.foreach { v => check(v, Set("v")); c.int(number(v, "v", min = -1)) }
          };
          out.record(389)
        }
        out.record(298)
      def page(e: Elem): Unit =
        check(e, Set("fld", "item", "hier", "name", "cap"));
        emit(289) { c =>
          c.int(number(e, "fld")); c.int(number(e, "item", 0x1000fe));
          c.int(number(e, "hier", -1, min = -1)); c.byte(bit(e, "name") | (bit(e, "cap") << 1))
          attr(e, "name").foreach(c.wideString); attr(e, "cap").foreach(c.wideString)
        };
        out.record(290)
      def data(e: Elem): Unit =
        check(e, Set("fld", "subtotal", "showDataAs", "baseField", "baseItem", "numFmtId", "name"))
        emit(293) { c =>
          c.int(number(e, "fld")); c.int(choice(e, "subtotal", totals));
          c.int(choice(e, "showDataAs", displays)); c.int(number(e, "baseField", -1, min = -1));
          c.int(number(e, "baseItem", 1048832)); c.int(number(e, "numFmtId"));
          c.byte(bit(e, "name")); attr(e, "name").foreach(c.wideString)
        };
        out.record(294)
      all.foreach { e =>
        e.label match
          case "location" =>
            check(
              e,
              Set(
                "ref",
                "firstHeaderRow",
                "firstDataRow",
                "firstDataCol",
                "rowPageCount",
                "colPageCount"
              )
            )
            val r = range(required(e, "ref"));
            emit(314) { c =>
              putRange(c, r); c.int(number(e, "firstHeaderRow") + r.rowStart.index0);
              c.int(number(e, "firstDataRow") + r.rowStart.index0);
              c.int(number(e, "firstDataCol") + r.colStart.index0);
              c.int(number(e, "rowPageCount")); c.int(number(e, "colPageCount"))
            };
            out.record(313)
          case k if PivotCubeAxes.tags(k) => PivotCubeAxes.write(p)(out, e)
          case "formats" => PivotAreas.writeFormats(p)(out, e)
          case "chartFormats" => PivotAreas.writeCharts(p)(out, e)
          case "pivotFields" => block(e, "pivotField", 287, 288)(field)
          case "rowFields" => axis(e, 309)
          case "colFields" => axis(e, 311)
          case "rowItems" => block(e, "i", 299, 300)(line)
          case "colItems" => block(e, "i", 301, 302)(line)
          case "pageFields" => block(e, "pageField", 291, 292)(page)
          case "dataFields" => block(e, "dataField", 295, 296)(data)
          case "pivotTableStyleInfo" =>
            check(e, styleFlags.toSet + "name");
            emit(513) { c =>
              c.short(mask(e, styleFlags) << 1); attr(e, "name").fold(c.int(-1))(c.wideString)
            }
          case "extLst" =>
            check(e, Set.empty, Set("ext"))
            children(e).foreach { x =>
              val uri = required(x, "uri"); val kids = children(x)
              kids match
                case Vector(v)
                    if uri == uri14 && v.namespace == ns14 && v.label == "pivotTableDefinition" =>
                  check(
                    v,
                    e14.toSet ++ Set(
                      "allocationMethod",
                      "altText",
                      "altTextSummary",
                      "weightExpression"
                    )
                  )
                  emit(35)(_.int(0xe02));
                  emit(1062) { c =>
                    c.int(0); c.byte(mask(v, e14) ^ 16);
                    c.int(choice(v, "allocationMethod", alloc));
                    Vector("altText", "altTextSummary", "weightExpression").foreach(k =>
                      attr(v, k).fold(c.int(-1))(c.wideString)
                    )
                  };
                  out.record(1063); out.record(36)
                case Vector(v)
                    if uri == uri16 && v.namespace == ns16 && v.label == "pivotTableDefinition16" =>
                  check(v, e16.toSet); emit(35)(_.int(0x1103))
                  val bits = mask(v, e16, 3)
                  emit(5000) { c => e16.indices.foreach(i => c.byte((bits >>> i) & 1)) };
                  out.record(5001);
                  out.record(36)
                case _ => notes += s"untranslated pivot table extension $uri"
            }
          case k => fail(s"unsupported pivot table section $k")
      };
      out.record(315)
    }
    Right(result -> notes.result())
