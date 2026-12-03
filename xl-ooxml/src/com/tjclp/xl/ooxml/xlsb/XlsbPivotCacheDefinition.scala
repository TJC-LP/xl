package com.tjclp.xl.ooxml.xlsb

import java.time.LocalDateTime
import scala.util.Try
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, TopScope}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil

/**
 * MS-XLSB §2.1.7.38 cache definition. Cache dictionaries and source columns keep physical order.
 */
private[xl] object XlsbPivotCacheDefinition:
  private def bit(o: Option[?]): Int = if o.isDefined then 1 else 0
  private val mainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  private val x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val extUri = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"
  private val bookFlags = Vector(
    "saveData",
    "invalid",
    "refreshOnLoad",
    "optimizeMemory",
    "enableRefresh",
    "backgroundQuery",
    "upgradeOnRefresh",
    "tupleCache"
  )
  private val dictFlags = Vector(
    "containsSemiMixedTypes",
    "containsNonDate",
    "containsDate",
    "containsString",
    "containsBlank",
    "containsMixedTypes",
    "containsNumber",
    "containsInteger"
  )
  private val extraFlags =
    Vector("slicerData", "supportSubqueryCalcMem", "supportSubqueryNonVisual", "supportAddCalcMems")
  private val types = Vector("worksheet", "external", "consolidation", "scenario")

  private val nanosPerDay = 86400000000000L
  private def serial(dt: LocalDateTime, date1904: Boolean): Double =
    CellValue.dateTimeToExcelSerial(
      dt.toLocalDate.atStartOfDay(),
      date1904
    ) + dt.toLocalTime.toNanoOfDay.toDouble / nanosPerDay.toDouble

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Elem] = fromBinary(path, bytes, false)
  def fromBinary(path: String, bytes: Array[Byte], date1904: Boolean): XLResult[Elem] = boundary:
    val p = new PivotPart(path, e => break(Left(e)))
    import p.*
    def dateText(value: Double): String =
      val whole = math.floor(value)
      if whole < 0 || whole >= 2958466 || !date1904 && whole == 60 then
        fail("invalid pivot cache date serial")
      val date = CellValue.excelSerialToDateTime(whole, date1904).toLocalDate
      val dt = date.atStartOfDay().plusNanos(math.round((value - whole) * nanosPerDay.toDouble))
      if dt.getYear > 9999 || serial(dt, date1904) != value then
        fail("pivot cache date bound cannot be represented to nanosecond precision")
      java.time.format.DateTimeFormatter.ISO_LOCAL_DATE_TIME.format(dt)
    val s = new Stream(bytes)
    val uid = Option.when(s.nextKind == 37) {
      val ac = s.read(37);
      if ac.word() != 1 || ac.word() != 0x1000 || ac.word() != 0x8000 then
        fail("unsupported pivot cache alternate content");
      ac.end()
      val id = get(XlsbStyleUids.text(s.read(3072).record)); s.empty(38); XlsbStyleUids.Uid(0, id)
    }
    val h = s.read(179)
    val versions = Vector("refreshedVersion", "minRefreshableVersion", "createdVersion").map(
      _ -> h.byte().toString
    )
    val opts = h.byte(); val limit = h.int(); val date = h.double(); val more = h.byte();
    val records = h.unsigned()
    val by = Option.when((more & 1) != 0)(h.wide(255))
    val recordId = Option.when((more & 2) != 0)(h.wide())
    if by.isEmpty then h.int()
    h.end()
    val src = s.read(185);
    val sourceType = types.lift(src.int()).getOrElse(fail("unrecognized pivot cache source type"))
    val conn = src.unsigned(); src.end()
    val ws = Option.when(s.nextKind == 187) {
      val c = s.read(187); val name = (c.byte() & 1) != 0; val built = (c.byte() & 1) != 0;
      val f = c.byte()
      val sh = Option.when((f & 2) != 0)(c.wide(31)); val rid = Option.when((f & 1) != 0)(c.wide())
      val v = if name then
        val text = c.wide()
        if built then fail("built-in pivot worksheet source name")
        "name" -> text
      else "ref" -> c.coordinates()
      c.end(); s.empty(188); withId(xml("worksheetSource", Vector(v) ++ sh.map("sheet" -> _)), rid)
    }
    s.empty(186)
    val source = xml(
      "cacheSource",
      Vector("type" -> sourceType) ++ Option.when(conn != "0")("connectionId" -> conn),
      ws.toList
    )
    val fh = s.read(181); val n = fh.int(); fh.end()
    if n < 1 || n > 16384 then fail("invalid cache field count")
    val fields = Vector.newBuilder[Elem]
    val calculated = scala.collection.mutable.Map.empty[Int, (Array[Byte], Vector[Int])]
    for slot <- 0 until n do
      val c = s.read(183); val f = c.word(); val fmt = c.unsigned(); val sql = c.word().toShort;
      val hierarchy = c.unsigned(); val level = c.unsigned()
      if c.int() != 0 then fail("unsupported OLAP cache field property map")
      val name = c.wide(); val caption = Option.when((f & 8) != 0)(c.wide())
      val formula = Option.when((f & 256) != 0) {
        val start = c.offset
        val length = c.int()
        if length <= 0 || length > 16384 || length > c.record.payloadSize - c.offset then
          fail("invalid pivot formula length")
        c.offset += length
        val extra = c.int()
        if extra < 0 || extra > c.record.payloadSize - c.offset then
          fail("invalid pivot formula ancillary length")
        c.offset += extra
        c.record.payloadBytes.slice(start, c.offset)
      }
      val prop = Option.when((f & 512) != 0)(c.wide()); c.end()
      val shared = Option.when(s.nextKind == 189) {
        val d = s.read(189); val bits = d.word(); val count = d.int()
        if count < 0 || count > 1048576 then fail("invalid pivot dictionary count")
        val bounds =
          if (bits & 256) == 0 then Vector.empty
          else
            val lo = d.double(); val hi = d.double()
            if (bits & 4) != 0 && (bits & 32) == 0 then
              Vector(
                "minDate" -> dateText(lo),
                "maxDate" -> dateText(hi)
              )
            else if (bits & 64) != 0 then
              Vector("minValue" -> lo.toString, "maxValue" -> hi.toString)
            else Vector.empty
        d.end()
        val items = Vector.newBuilder[Elem]; var seen = 0
        while seen < count do
          val kind = s.nextKind
          if kind == 191 then
            val run = s.read(191);
            val item = Map(1 -> 21, 2 -> 24, 16 -> 23, 32 -> 25)
              .getOrElse(run.word(), fail("invalid pivot dictionary run type"));
            val size = run.int()
            if size <= 0 || size > count - seen then fail("invalid pivot dictionary run length")
            for _ <- 0 until size do
              val (e, next) = get(XlsbPivotValues.read(run.record, run.offset, item));
              run.offset = next; items += e
            run.end(); s.empty(192); seen += size
          else
            if kind < 20 || kind > 32 || kind == 26 then
              fail(s"unsupported pivot dictionary item $kind")
            val item = s.read(kind);
            val (v, offset) =
              get(XlsbPivotValues.read(item.record, 0, if kind > 26 then kind - 7 else kind));
            item.offset = offset
            val value =
              if kind <= 25 then v
              else
                val flags = item.word()
                if (flags & 4) != 0 then fail("unsupported OLAP cache item caption")
                if item.int() != 0 then fail("unsupported pivot item member properties")
                xml(
                  v.label,
                  v.attributes.asAttrMap.toVector ++ Vector(
                    "u" -> (flags & 1).toString,
                    "f" -> ((flags >>> 1) & 1).toString
                  )
                )
            item.end(); items += value; seen += 1
        s.empty(190);
        xml(
          "sharedItems",
          flags(dictFlags, bits) ++ bounds ++ Vector(
            "longText" -> ((bits >>> 9) & 1).toString,
            "count" -> count.toString
          ),
          items.result()
        )
      }
      val refs =
        if s.nextKind != 253 then Vector.empty
        else
          val header = s.read(253); val size = header.int(); header.end()
          if formula.isEmpty || size < 1 || size > n then
            fail("invalid pivot formula field references")
          val entries = Vector.fill(size) {
            val ref = s.read(255); val id = ref.int(); val fn = ref.byte(); val error = ref.byte();
            ref.end(); s.empty(256)
            if id < 0 || id >= n || !Set(0, 1, 255)(fn) || (error & 1) != 0 then
              fail("unsupported pivot formula field reference metadata")
            id
          }
          s.empty(254); entries
      formula.foreach(bytes => calculated.update(slot, bytes -> refs))
      s.empty(184)
      fields += xml(
        "cacheField",
        Vector(
          "name" -> name,
          "numFmtId" -> fmt,
          "sqlType" -> sql.toString,
          "hierarchy" -> hierarchy,
          "level" -> level,
          "databaseField" -> ((f >>> 2) & 1).toString,
          "serverField" -> (f & 1).toString,
          "uniqueList" -> (1 - ((f >>> 1) & 1)).toString,
          "memberPropertyField" -> ((f >>> 4) & 1).toString
        ) ++ caption.map("caption" -> _) ++ prop.map("propertyName" -> _),
        shared.toList
      )
    s.empty(182)
    val ext = Option.when(s.nextKind == 35) {
      val start = s.read(35); if start.int() != 0xe02 then fail("unknown pivot cache extension");
      start.end()
      val d = s.read(1066); if d.int() != 0 then fail("unsupported pivot cache extension header")
      val mask = d.byte(); val id = d.unsigned(); d.end(); s.empty(1067); s.empty(36)
      val inner = xml(
        "pivotCacheDefinition",
        flags(extraFlags, mask) ++ Vector("pivotCacheId" -> id)
      ).copy(prefix = "x14", scope = NamespaceBinding("x14", x14, TopScope))
      xml("extLst", child = Vector(xml("ext", Vector("uri" -> extUri), Vector(inner))))
    }
    s.empty(180); s.eof()
    val attrs = versions ++ flags(bookFlags, opts).zip(flags(bookFlags, 17)).collect {
      case (actual, default) if actual != default => actual
    } ++ Vector(
      "recordCount" -> records,
      "refreshedDate" -> date.toString,
      "supportSubquery" -> ((more >>> 2) & 1).toString,
      "supportAdvancedDrill" -> ((more >>> 3) & 1).toString
    ) ++ Option.when(limit >= 0)("missingItemsLimit" -> limit.toString) ++ by.map(
      "refreshedBy" -> _
    )
    val originals = fields.result()
    val fieldNames = originals.map(e => required(e, "name"))
    val resolved = originals.zipWithIndex.map { (e, slot) =>
      calculated.get(slot).fold(e) { (wire, refs) =>
        e % new scala.xml.UnprefixedAttribute(
          "formula",
          get(XlsbPivotFormula.decode(wire, refs, fieldNames)),
          scala.xml.Null
        )
      }
    }
    val result = withId(
      xml(
        "pivotCacheDefinition",
        attrs,
        Vector(source, xml("cacheFields", Vector("count" -> n.toString), resolved)) ++ ext
      ).copy(scope =
        (<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>).scope
      ),
      recordId
    )
    Right(p.withRevision(result, uid))

  def binary(path: String, root: Elem): XLResult[Array[Byte]] = binary(path, root, false)
  def binary(path: String, root: Elem, date1904: Boolean): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, e => break(Left(e)))
    import p.*
    if root.label != "pivotCacheDefinition" then fail("expected pivotCacheDefinition")
    val allowed = bookFlags.toSet ++ Set(
      "r:id",
      "recordCount",
      "refreshedDate",
      "refreshedBy",
      "createdVersion",
      "refreshedVersion",
      "minRefreshableVersion",
      "supportSubquery",
      "supportAdvancedDrill",
      "missingItemsLimit"
    )
    val attrNames = root.attributes.asAttrMap.keys.filter { key =>
      val prefix = key.takeWhile(_ != ':')
      key.contains(':') && ((root.getNamespace(prefix) == XmlUtil.nsRelationships && key.endsWith(
        ":id"
      )) ||
        (root.getNamespace(prefix) == XlsbStyleUids.ns && key.endsWith(":uid")) ||
        (root.getNamespace(
          prefix
        ) == "http://schemas.openxmlformats.org/markup-compatibility/2006" && key.endsWith(
          ":Ignorable"
        )))
    }.toSet
    check(root, allowed ++ attrNames, Set("cacheSource", "cacheFields", "extLst"))
    def one(e: Elem, k: String) = children(e).filter(_.label == k) match
      case Vector(v) => v
      case _ => fail(s"expected one $k")
    def optional(e: Elem, k: String) = children(e).filter(_.label == k) match
      case Vector() => None
      case Vector(v) => Some(v)
      case _ => fail(s"multiple $k")
    val source = one(root, "cacheSource"); val fields = one(root, "cacheFields")
    val ext = optional(root, "extLst")
    val uid = get(XlsbStyleUids.prefix(root))
    Right(Biff12Out.encode { o =>
      def emit(kind: Int)(f: Biff12Out => Unit): Unit = o.record(kind, Biff12Out.encode(f))
      o.bytes(uid)
      emit(179) { h =>
        Vector("refreshedVersion", "minRefreshableVersion", "createdVersion").foreach(k =>
          h.byte(number(root, k, max = 255))
        )
        h.byte(mask(root, bookFlags, 17));
        h.int(number(root, "missingItemsLimit", -1, -1, 1048576));
        h.double(decimal(root, "refreshedDate"))
        val by = attr(root, "refreshedBy"); val records = rid(root)
        h.byte(
          bit(by) | bit(records) << 1 | (if bool(root, "supportSubquery") then 4
                                         else 0) | (if bool(root, "supportAdvancedDrill") then 8
                                                    else 0)
        )
        h.int(number(root, "recordCount"));
        by.foreach { u =>
          if u.length > 255 then fail("refreshedBy exceeds 255 characters"); h.wideString(u)
        };
        records.foreach(h.wideString)
        if by.isEmpty then h.int(0)
      }
      check(source, Set("type", "connectionId"), Set("worksheetSource"))
      val typ = types.indexOf(required(source, "type"))
      if typ < 0 || typ > 1 then fail("unsupported cache source type")
      emit(185) { h => h.int(typ); h.int(number(source, "connectionId")) }
      val ws = optional(source, "worksheetSource")
      if (typ == 0) != ws.isDefined then fail("worksheet source mismatch")
      ws.foreach { w =>
        check(
          w,
          Set("name", "sheet", "ref") ++ w.attributes.asAttrMap.keySet.filter(k =>
            k.endsWith(":id") && w.getNamespace(k.takeWhile(_ != ':')) == XmlUtil.nsRelationships
          )
        )
        val named = attr(w, "name"); val sh = attr(w, "sheet"); val rel = rid(w);
        val ref = attr(w, "ref")
        if named.isDefined == ref.isDefined then fail("worksheet source requires one name or range")
        emit(187) { c =>
          c.byte(bit(named)); c.byte(0); c.byte(bit(rel) | bit(sh) << 1); sh.foreach(c.wideString);
          rel.foreach(c.wideString)
          named.foreach(c.wideString); ref.foreach(v => putRange(c, range(v)))
        };
        o.record(188)
      };
      o.record(186)
      check(fields, Set("count"), Set("cacheField")); val fs = children(fields)
      if fs.isEmpty || fs.size > 16384 then fail("invalid pivot cache field count")
      count(fields, fs.size); emit(181)(_.int(fs.size))
      val allNames = fs.map(f => required(f, "name"))
      fs.foreach { f =>
        check(
          f,
          Set(
            "name",
            "caption",
            "numFmtId",
            "databaseField",
            "serverField",
            "uniqueList",
            "memberPropertyField",
            "sqlType",
            "hierarchy",
            "level",
            "propertyName",
            "formula"
          ),
          Set("sharedItems")
        )
        val name = required(f, "name"); val caption = attr(f, "caption");
        val prop = attr(f, "propertyName")
        val formula = attr(f, "formula").map(text => get(XlsbPivotFormula.encode(text, allNames)))
        if formula.nonEmpty && bool(f, "databaseField", true) then
          fail("calculated pivot field must not be a source field")
        if name.isEmpty || name.length > 32767 then fail("invalid pivot field name")
        emit(183) { c =>
          c.short(
            (if bool(f, "serverField") then 1 else 0) | (if bool(f, "uniqueList", true) then 0
                                                         else 2) |
              (if bool(f, "databaseField", true) then 4
               else 0) | (bit(caption) << 3) | (if bool(f, "memberPropertyField") then 16
                                                else 0) | (bit(prop) << 9) | (bit(formula) << 8)
          )
          c.int(number(f, "numFmtId")); c.short(number(f, "sqlType", min = -32768, max = 32767));
          c.int(number(f, "hierarchy")); c.int(number(f, "level")); c.int(0)
          c.wideString(name); caption.foreach(c.wideString); formula.foreach(v => c.bytes(v._1));
          prop.foreach(c.wideString)
        }
        optional(f, "sharedItems").foreach { d =>
          check(
            d,
            dictFlags.toSet ++ Set(
              "count",
              "longText",
              "minValue",
              "maxValue",
              "minDate",
              "maxDate"
            ),
            XlsbPivotValues.tags.toSet - "x"
          )
          val items = children(d); count(d, items.size)
          if items.size > 1048576 then fail("pivot dictionary too large")
          val bits = mask(d, dictFlags, 11)
          val paired = Vector(("minValue", "maxValue"), ("minDate", "maxDate")).filter((a, b) =>
            attr(d, a).isDefined || attr(d, b).isDefined
          )
          if paired.size > 1 then fail("mixed pivot cache bounds")
          val bounds = paired.flatMap { (a, b) =>
            if (a == "minDate") != ((bits & 4) != 0 && (bits & 32) == 0) then
              fail("incorrect pivot cache bounds type")
            Vector(a, b).map { k =>
              val v = required(d, k)
              if k.endsWith("Date") then
                Try(serial(LocalDateTime.parse(v), date1904)).toOption
                  .filter(d => d >= 0 && d < 2958466)
                  .getOrElse(fail("invalid pivot cache date bound"))
              else decimal(d, k)
            }
          }
          emit(189) { c =>
            c.short(
              bits | (if bounds.nonEmpty then 256 else 0) | (if bool(d, "longText") then 512 else 0)
            );
            c.int(items.size); bounds.foreach(c.double)
          }
          items.foreach { e =>
            check(e, Set("v", "u", "f"))
            val (kind, data) = get(XlsbPivotValues.write(e))
            val mask = (if bool(e, "u") then 1 else 0) | (if bool(e, "f") then 2 else 0)
            if mask == 0 then o.record(kind, data)
            else emit(kind + 7) { c => c.bytes(data); c.short(mask); c.int(0) }
          };
          o.record(190)
        };
        formula.map(_._2).filter(_.nonEmpty).foreach { refs =>
          emit(253)(_.int(refs.size));
          refs.foreach { id => emit(255) { r => r.int(id); r.byte(1); r.byte(0) }; o.record(256) };
          o.record(254)
        }
        o.record(184)
      };
      o.record(182)
      ext.foreach { list =>
        check(list, Set.empty, Set("ext")); val e = one(list, "ext");
        check(e, Set("uri"), Set("pivotCacheDefinition"))
        val d = one(e, "pivotCacheDefinition")
        if required(e, "uri") != extUri || d.namespace != x14 then
          fail("unsupported pivot cache extension")
        check(d, extraFlags.toSet + "pivotCacheId")
        emit(35)(_.int(0xe02));
        emit(1066) { r => r.int(0); r.byte(mask(d, extraFlags)); r.int(number(d, "pivotCacheId")) };
        o.record(1067); o.record(36)
      }
      o.record(180)
    })
