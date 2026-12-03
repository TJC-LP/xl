package com.tjclp.xl.ooxml.xlsb

import java.util.Locale
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, PrefixedAttribute, TopScope}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil

/** Office 2010 slicer views and tabular slicer caches (MS-XLSB §§2.1.7.47–48). */
private[xl] object XlsbSlicers:
  val ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
  private val tableUri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}"
  private val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
  private val revision = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"
  private val rootScope =
    (<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/>).scope
  val crossFilters = Vector("none", "showItemsWithDataAtTop", "showItemsWithNoData")
  final case class Pivot(sheetId: Long, name: String)
  final case class Item(index: Long, selected: Boolean, noData: Boolean)
  sealed trait Definition:
    def name: String
    def field: String
    def uid: Option[String]

  final case class ListCache(
    name: String,
    field: String,
    tableId: Long,
    columnId: Long,
    ascending: Boolean,
    customListSort: Boolean,
    crossFilter: Int,
    uid: Option[String]
  ) extends Definition

  final case class Cache(
    name: String,
    field: String,
    pivots: Vector[Pivot],
    pivotCacheId: Long,
    ascending: Boolean,
    customListSort: Boolean,
    showMissing: Boolean,
    crossFilter: Int,
    items: Vector[Item],
    uid: Option[String]
  ) extends Definition
  final case class View(
    name: String,
    cache: String,
    caption: Option[String],
    start: Long,
    columns: Int,
    level: Long,
    rowHeight: Long,
    style: Option[String],
    showCaption: Boolean,
    locked: Boolean,
    uid: Option[String]
  )

  private def text(s: String): String =
    val escaped = XmlUtil.escapeXstringAttr(s); val out = new StringBuilder()
    escaped.codePoints().forEachOrdered { cp =>
      if cp < 32 && cp != 9 && cp != 10 && cp != 13 || cp >= 0xd800 && cp <= 0xdfff || cp >= 0xfffe && cp <= 0xffff
      then out.append(f"_x${cp}%04X_")
      else out.appendAll(Character.toChars(cp))
    }
    out.result()
  private def flag(b: Boolean) = if b then "1" else "0"
  private def key(s: String) = s.toLowerCase(Locale.ROOT)
  private def withUid(e: Elem, uid: Option[String]): Elem = uid.fold(e)(v =>
    e.copy(
      scope = NamespaceBinding("mc", mc, NamespaceBinding("xr10", revision, e.scope)),
      attributes = PrefixedAttribute(
        "mc",
        "Ignorable",
        "xr10",
        PrefixedAttribute("xr10", "uid", v, e.attributes)
      )
    )
  )
  private def xmlUid(e: Elem) = e.attribute(revision, "uid").map(_.text)
  private def extraAttrs(e: Elem): Set[String] = e.attributes.asAttrMap.keySet.filter { k =>
    val pieces = k.split(":", 2)
    pieces.length == 2 && ((pieces(1) == "Ignorable" && e.getNamespace(pieces(0)) == mc) || (pieces(
      1
    ) == "uid" && e.getNamespace(pieces(0)) == revision))
  }
  private def tabs(p: PivotPart, vals: Vector[Pivot]): Unit =
    if vals.exists(v =>
        v.sheetId < 1 || v.sheetId > 0xffffffffL || v.name.isEmpty || v.name.length > 255
      ) || vals.distinctBy(v => (v.sheetId, key(v.name))).size != vals.size
    then p.fail("invalid or duplicate slicer PivotTable binding")
  private def checkCache(p: PivotPart, c: Cache): Unit =
    tabs(p, c.pivots)
    if c.name.isEmpty || c.name.length > 255 || c.field.isEmpty || c.field.length > 32767 || c.pivotCacheId < 1 || c.pivotCacheId > 0xffffffffL || !crossFilters.indices
        .contains(c.crossFilter)
    then p.fail("invalid slicer cache definition")
    if c.items.size > 1048576 || c.items.exists(i =>
        i.index < 0 || i.index > 0xffffffffL
      ) || c.items.distinctBy(_.index).size != c.items.size
    then p.fail("invalid or duplicate tabular slicer items")
  private def checkViews(p: PivotPart, vs: Vector[View]): Unit =
    if vs.isEmpty || vs.distinctBy(v => key(v.name)).size != vs.size then
      p.fail("empty slicer list or duplicate slicer name")
    vs.foreach { v =>
      if v.name.isEmpty || v.name.length > 255 || v.cache.isEmpty || v.cache.length > 255 || v.caption
          .exists(_.length > 32767) || v.style.exists(
          _.length > 255
        ) || v.columns < 1 || v.columns > 20000 ||
        Vector(v.start, v.level, v.rowHeight).exists(n => n < 0 || n > 0xffffffffL)
      then p.fail("invalid slicer view properties")
    }
  private def uid(p: PivotPart)(s: p.Stream): Option[String] = Option.when(s.nextKind == 37) {
    val a = s.read(37);
    if a.word() != 1 || a.word() < 0x1000 || a.word() != 0x8000 then
      p.fail("unsupported slicer revision UID selector")
    a.end(); val value = p.get(XlsbStyleUids.text(s.read(3072).record)); s.empty(38); value
  }

  private def checkList(p: PivotPart, c: ListCache): Unit =
    if c.name.isEmpty || c.name.length > 255 || c.field.isEmpty || c.field.length > 32767 ||
      !Vector(c.tableId, c.columnId).forall(n => n > 0 && n <= 0xffffffffL) ||
      !crossFilters.indices.contains(c.crossFilter)
    then p.fail("invalid table slicer definition")

  def cacheFromBinary(path: String, b: Array[Byte]): XLResult[Definition] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    val s = new Stream(b); s.empty(1075); val uuid = uid(p)(s)
    val h = s.read(1077); val name = h.wide(255); val field = h.wide(); h.end()
    val pivots =
      if s.nextKind != 1085 then Vector.empty
      else
        val c = s.read(1085); val n = c.int();
        if n < 0 || n > (c.record.payloadSize - 4) / 8 then fail("invalid slicer pivot count")
        val all = Vector.fill(n)(Pivot(Integer.toUnsignedLong(c.int()), c.wide(255))); c.end(); all
    if s.nextKind == 35 then
      val ext = s.read(35)
      if ext.int() != 0x0f03 || pivots.nonEmpty then
        fail("unsupported table slicer cache extension")
      ext.end()
      val table = s.read(2077)
      if table.int() != 0 then fail("unsupported table slicer FRTHeader")
      val col = Integer.toUnsignedLong(table.int())
      val id = Integer.toUnsignedLong(table.int())
      val flags = table.byte()
      if (flags & 3) != 1 && (flags & 3) != 2 then fail("invalid table slicer sort order")
      table.end(); s.empty(2078); s.empty(36); s.empty(1078); s.empty(1076); s.eof()
      val result = ListCache(
        name,
        field,
        id,
        col,
        (flags & 3) == 1,
        (flags & 16) != 0,
        (flags >>> 2) & 3,
        uuid
      )
      checkList(p, result); break(Right(result))
    if s.nextKind != 1100 then fail(s"unsupported slicer cache data record ${s.nextKind}")
    val tab = s.read(1100); tab.int(); val id = Integer.toUnsignedLong(tab.int());
    val flags = tab.byte(); tab.end()
    val order = flags & 3;
    if order != 1 && order != 2 then fail("invalid tabular slicer sort order")
    val cells = s.read(1102); val n = cells.int()
    if n < 0 || n > 1048576 || (cells.record.payloadSize - 4).toLong != n.toLong * 5 then
      fail("invalid tabular slicer count")
    val items = Vector.fill(n) {
      val i = Integer.toUnsignedLong(cells.int()); val f = cells.byte();
      Item(i, (f & 1) != 0, (f & 2) != 0)
    }
    cells.end(); s.empty(1101); s.empty(1078); s.empty(1076); s.eof()
    val result = Cache(
      name,
      field,
      pivots,
      id,
      order == 1,
      (flags & 16) != 0,
      (flags & 32) != 0,
      (flags >>> 2) & 3,
      items,
      uuid
    )
    checkCache(p, result); Right(result)

  def cacheFromXml(path: String, e: Elem): XLResult[Definition] = boundary:
    val p = new PivotPart(path, err => break(Left(err))); import p.*
    if e.label != "slicerCacheDefinition" || e.namespace != ns then
      fail("invalid slicer cache root")
    check(e, Set("name", "sourceName") ++ extraAttrs(e), Set("pivotTables", "data", "extLst"))
    val xs = children(e)
    def exactly(xs: Vector[Elem], k: String) = xs.filter(_.label == k) match
      case Vector(one) if one.namespace == ns => one
      case _ => fail(s"expected one slicer $k")
    val lists = xs.filter(_.label == "pivotTables");
    if lists.size > 1 then fail("duplicate slicer pivot bindings")
    val pivots = lists.flatMap { l =>
      check(l, Set.empty, Set("pivotTable"));
      children(l).map { x =>
        check(x, Set("tabId", "name")); required(x, "tabId");
        Pivot(
          Integer.toUnsignedLong(number(x, "tabId")),
          XmlUtil.decodeXstring(required(x, "name"))
        )
      }
    }
    if xs.exists(_.label == "extLst") then
      val list = exactly(xs, "extLst")
      check(list, Set.empty, Set("ext"))
      if xs.exists(_.label == "data") || pivots.nonEmpty then
        fail("mixed table and pivot slicer data")
      val table = children(list) match
        case Vector(ext)
            if ext.label == "ext" && ext.namespace == "http://schemas.openxmlformats.org/spreadsheetml/2006/main" && attr(
              ext,
              "uri"
            ).exists(_.equalsIgnoreCase(tableUri)) =>
          check(ext, Set("uri"), Set("tableSlicerCache"))
          children(ext) match
            case Vector(t) if t.label == "tableSlicerCache" && t.namespace == x15 => t
            case _ => fail("unsupported table slicer data")
        case _ => fail("unsupported slicer cache extension")
      check(table, Set("tableId", "column", "sortOrder", "customListSort", "crossFilter"))
      val sort = attr(table, "sortOrder").getOrElse("ascending")
      if sort != "ascending" && sort != "descending" then fail("invalid table slicer sort order")
      val result = ListCache(
        XmlUtil.decodeXstring(required(e, "name")),
        XmlUtil.decodeXstring(required(e, "sourceName")),
        Integer.toUnsignedLong(number(table, "tableId")),
        Integer.toUnsignedLong(number(table, "column")),
        sort == "ascending",
        bool(table, "customListSort", true),
        crossFilters.indexOf(attr(table, "crossFilter").getOrElse(crossFilters(1))),
        xmlUid(e)
      )
      checkList(p, result); break(Right(result))
    val data = exactly(xs, "data"); check(data, Set.empty, Set("tabular"));
    val t = exactly(children(data), "tabular")
    check(
      t,
      Set("pivotCacheId", "sortOrder", "customListSort", "showMissing", "crossFilter"),
      Set("items")
    )
    required(t, "pivotCacheId"); val i = exactly(children(t), "items");
    check(i, Set("count"), Set("i")); val raw = children(i); count(i, raw.size)
    val sort = attr(t, "sortOrder").getOrElse("ascending");
    if sort != "ascending" && sort != "descending" then fail("unsupported tabular slicer ordering")
    val items = raw.map { x =>
      check(x, Set("x", "s", "nd")); required(x, "x");
      Item(Integer.toUnsignedLong(number(x, "x")), bool(x, "s"), bool(x, "nd"))
    }
    val cache = Cache(
      XmlUtil.decodeXstring(required(e, "name")),
      XmlUtil.decodeXstring(required(e, "sourceName")),
      pivots,
      Integer.toUnsignedLong(number(t, "pivotCacheId")),
      sort == "ascending",
      bool(t, "customListSort", true),
      bool(t, "showMissing", true),
      crossFilters.indexOf(attr(t, "crossFilter").getOrElse(crossFilters(1))),
      items,
      xmlUid(e)
    )
    checkCache(p, cache); Right(cache)

  def cacheBinary(path: String, definition: Definition): XLResult[Array[Byte]] = definition match
    case c: Cache => pivotBinary(path, c)
    case c: ListCache =>
      boundary:
        val p = new PivotPart(path, e => break(Left(e))); checkList(p, c)
        val prefix = p.get(XlsbStyleUids.prefixValue(c.uid))
        Right(Biff12Out.encode { o =>
          o.record(1075); o.bytes(prefix)
          o.record(1077, Biff12Out.encode { r => r.wideString(c.name); r.wideString(c.field) })
          o.record(1085, Biff12Out.encode(_.int(0)))
          o.record(35, Biff12Out.encode(_.int(0x0f03)))
          o.record(
            2077,
            Biff12Out.encode { r =>
              r.int(0); r.int(c.columnId.toInt); r.int(c.tableId.toInt)
              r.byte(
                (if c.ascending then 1 else 2) | (c.crossFilter << 2) | (if c.customListSort then 16
                                                                         else 0)
              )
            }
          )
          o.record(2078); o.record(36); o.record(1078); o.record(1076)
        })
  private def pivotBinary(path: String, c: Cache): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); checkCache(p, c);
    val u = p.get(XlsbStyleUids.prefixValue(c.uid))
    Right(Biff12Out.encode { o =>
      o.record(1075); o.bytes(u);
      o.record(1077, Biff12Out.encode { r => r.wideString(c.name); r.wideString(c.field) })
      if c.pivots.nonEmpty then
        o.record(
          1085,
          Biff12Out.encode { r =>
            r.int(c.pivots.size);
            c.pivots.foreach(v => { r.int(v.sheetId.toInt); r.wideString(v.name) })
          }
        )
      o.record(
        1100,
        Biff12Out.encode { r =>
          r.int(0); r.int(c.pivotCacheId.toInt);
          r.byte(
            (if c.ascending then 1
             else 2) | (c.crossFilter << 2) | (if c.customListSort then 16
                                               else 0) | (if c.showMissing then 32 else 0)
          )
        }
      )
      o.record(
        1102,
        Biff12Out.encode { r =>
          r.int(c.items.size);
          c.items.foreach(i => {
            r.int(i.index.toInt);
            r.byte((if i.selected then 1 else 0) | (if i.noData then 2 else 0))
          })
        }
      )
      o.record(1101); o.record(1078); o.record(1076)
    })
  def cacheXml(definition: Definition): Elem = definition match
    case c: Cache => pivotXml(c)
    case c: ListCache =>
      val scopes = NamespaceBinding(
        "x15",
        x15,
        NamespaceBinding(
          "x",
          "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          rootScope
        )
      )
      val attrs =
        Vector("tableId" -> c.tableId.toString, "column" -> c.columnId.toString) ++ Option.unless(
          c.ascending
        )("sortOrder" -> "descending") ++ Option.unless(c.customListSort)(
          "customListSort" -> "0"
        ) ++ Option.unless(c.crossFilter == 1)("crossFilter" -> crossFilters(c.crossFilter))
      val table = XmlUtil.elem("tableSlicerCache", attrs*)().copy(prefix = "x15", scope = scopes)
      val ext = XmlUtil.elem("ext", "uri" -> tableUri)(table).copy(prefix = "x", scope = scopes)
      val list = XmlUtil.elem("extLst")(ext).copy(scope = rootScope)
      withUid(
        XmlUtil
          .elem("slicerCacheDefinition", "name" -> text(c.name), "sourceName" -> text(c.field))(
            list
          )
          .copy(scope = rootScope),
        c.uid
      )
  private def pivotXml(c: Cache): Elem =
    def node(k: String, a: Seq[(String, String)], cs: Seq[Elem] = Vector.empty) =
      XmlUtil.elem(k, a*)(cs*).copy(scope = rootScope)
    val pivots = Option.when(c.pivots.nonEmpty)(
      node(
        "pivotTables",
        Nil,
        c.pivots.map(v =>
          node("pivotTable", Vector("tabId" -> v.sheetId.toString, "name" -> text(v.name)))
        )
      )
    )
    val items = node(
      "items",
      Vector("count" -> c.items.size.toString),
      c.items.map(i =>
        node(
          "i",
          Vector("x" -> i.index.toString) ++ Option.when(i.selected)("s" -> "1") ++ Option.when(
            i.noData
          )("nd" -> "1")
        )
      )
    )
    val tab = node(
      "tabular",
      Vector("pivotCacheId" -> c.pivotCacheId.toString) ++ Option.unless(c.ascending)(
        "sortOrder" -> "descending"
      ) ++ Option.unless(c.customListSort)("customListSort" -> "0") ++ Option.unless(c.showMissing)(
        "showMissing" -> "0"
      ) ++ Option.unless(c.crossFilter == 1)("crossFilter" -> crossFilters(c.crossFilter)),
      Vector(items)
    )
    withUid(
      node(
        "slicerCacheDefinition",
        Vector("name" -> text(c.name), "sourceName" -> text(c.field)),
        pivots.toList ++ Vector(node("data", Nil, Vector(tab)))
      ),
      c.uid
    )

  def viewsFromBinary(path: String, bytes: Array[Byte]): XLResult[Vector[View]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    val s = new Stream(bytes); s.empty(1115); val out = Vector.newBuilder[View]
    while s.nextKind == 37 || s.nextKind == 1083 do
      val u = uid(p)(s); val h = s.read(1083); val bits = h.byte();
      val first = Integer.toUnsignedLong(h.int()); val cols = h.int();
      val level = Integer.toUnsignedLong(h.int()); val height = Integer.toUnsignedLong(h.int())
      val name = h.wide(255); val cache = h.wide(255);
      val caption = Option.when((bits & 2) != 0)(h.wide());
      val style = Option.when((bits & 4) != 0)(h.wide(255)); h.end(); s.empty(1084)
      out += View(
        name,
        cache,
        caption,
        first,
        cols,
        level,
        height,
        style,
        (bits & 1) != 0,
        (bits & 8) != 0,
        u
      )
    s.empty(1116); s.eof(); val views = out.result(); checkViews(p, views); Right(views)
  def viewsFromXml(path: String, root: Elem): XLResult[Vector[View]] = boundary:
    val p = new PivotPart(path, err => break(Left(err))); import p.*
    if root.label != "slicers" || root.namespace != ns then fail("invalid slicer root")
    check(root, extraAttrs(root), Set("slicer"));
    val views = children(root).map { v =>
      if v.namespace != ns then fail("unsupported slicer namespace")
      check(
        v,
        Set(
          "name",
          "cache",
          "caption",
          "startItem",
          "columnCount",
          "level",
          "rowHeight",
          "style",
          "showCaption",
          "lockedPosition"
        ) ++ extraAttrs(v)
      );
      required(v, "rowHeight")
      View(
        XmlUtil.decodeXstring(required(v, "name")),
        XmlUtil.decodeXstring(required(v, "cache")),
        attr(v, "caption").map(XmlUtil.decodeXstring),
        Integer.toUnsignedLong(number(v, "startItem")),
        number(v, "columnCount", 1, 1, 20000),
        Integer.toUnsignedLong(number(v, "level")),
        Integer.toUnsignedLong(number(v, "rowHeight")),
        attr(v, "style").map(XmlUtil.decodeXstring),
        bool(v, "showCaption", true),
        bool(v, "lockedPosition"),
        xmlUid(v)
      )
    }
    checkViews(p, views); Right(views)
  def viewsBinary(path: String, views: Vector[View]): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); checkViews(p, views)
    Right(Biff12Out.encode { o =>
      o.record(1115);
      views.foreach { v =>
        o.bytes(p.get(XlsbStyleUids.prefixValue(v.uid)));
        o.record(
          1083,
          Biff12Out.encode { r =>
            r.byte(
              (if v.showCaption then 1 else 0) | (if v.caption.nonEmpty then 2
                                                  else 0) | (if v.style.nonEmpty then 4
                                                             else 0) | (if v.locked then 8 else 0)
            )
            r.int(v.start.toInt); r.int(v.columns); r.int(v.level.toInt); r.int(v.rowHeight.toInt);
            r.wideString(v.name); r.wideString(v.cache); v.caption.foreach(r.wideString);
            v.style.foreach(r.wideString)
          }
        );
        o.record(1084)
      };
      o.record(1116)
    })
  def viewsXml(views: Vector[View]): Elem =
    XmlUtil
      .elem("slicers")(views.map { v =>
        withUid(
          XmlUtil
            .elem(
              "slicer",
              (Vector(
                "name" -> text(v.name),
                "cache" -> text(v.cache),
                "rowHeight" -> v.rowHeight.toString
              ) ++ v.caption.map(x => "caption" -> text(x)) ++ v.style
                .map(x => "style" -> text(x)) ++
                Option.unless(v.columns == 1)("columnCount" -> v.columns.toString) ++ Option.unless(
                  v.showCaption
                )("showCaption" -> "0") ++ Option.when(v.locked)("lockedPosition" -> "1") ++ Option
                  .when(v.level != 0)("level" -> v.level.toString) ++ Option
                  .when(v.start != 0)("startItem" -> v.start.toString))*
            )()
            .copy(scope = rootScope),
          v.uid
        )
      }*)
      .copy(scope = rootScope)
