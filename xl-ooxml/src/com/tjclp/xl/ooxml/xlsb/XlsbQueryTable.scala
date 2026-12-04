package com.tjclp.xl.ooxml.xlsb

import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.error.XLResult

/** Properties of an external data range and its columns (§2.1.7.42). Reading never refreshes it. */
private[xl] object XlsbQueryTable:
  private val bools = Vector(
    "headers",
    "rowNumbers",
    "disableRefresh",
    "backgroundRefresh",
    "firstBackgroundRefresh",
    "refreshOnLoad",
    "",
    "",
    "fillFormulas",
    "removeDataOnSave",
    "disableEdit",
    "preserveFormatting",
    "adjustColumnWidth",
    "intermediate",
    "applyNumberFormats",
    "applyFontFormats",
    "applyAlignmentFormats",
    "applyBorderFormats",
    "applyPatternFormats",
    "applyWidthHeightFormats"
  )
  private val default = 1 | (1 << 3) | (1 << 11) | (1 << 12)
  private val grow = Vector("insertClear", "insertDelete", "overwriteClear")
  private val fields = Vector("dataBound", "fillFormulas", "rowNumbers", "clipped")

  def read(path: String, b: Array[Byte]): XLResult[Elem] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    val s = new Stream(b)
    val uid = Option.when(s.nextKind == 37) {
      val owner = get(Biff12.readExtension(s.read(37).record))
      if !Biff12.excelBlock(List(owner), 37) then fail("unsupported query table extension producer")
      val id = get(XlsbStyleUids.text(s.read(3072).record))
      s.empty(38)
      id
    }
    val h = s.read(447); val raw = h.int(); val flagsWord = raw ^ (1 << 9)
    val growth = grow.lift((raw >>> 6) & 3).getOrElse(fail("invalid query-table growth mode"))
    val fmt = h.word(); val id = h.unsigned(); val name = h.wide(255); h.end()
    val attrs = flags(bools, flagsWord).filter(_._1.nonEmpty) ++ Vector(
      "growShrinkType" -> growth,
      "autoFormatId" -> fmt.toString,
      "connectionId" -> id,
      "name" -> name
    )
    val refresh = Option.when(s.nextKind == 449) {
      val c = s.read(449); val opts = c.word();
      if !Set(0, 7)(opts & 7) then fail("inconsistent query-table sort/filter persistence")
      val next = c.unsigned(); val left = c.word(); val right = c.word(); c.end()
      val start = s.read(455); val size = start.int(); start.end();
      if size < 0 || size > 16384 then fail("invalid query-table field count")
      val fs = Vector.fill(size) {
        val q = s.read(457); val bits = q.int(); val field = q.unsigned(); val col = q.unsigned();
        val n = Option.when((bits & 16) != 0)("name" -> q.wide(255)); q.end(); s.empty(458)
        xml(
          "queryTableField",
          flags(fields, bits ^ 1) ++ Vector("id" -> field, "tableColumnId" -> col) ++ n
        )
      };
      s.empty(456)
      val del = Option.when(s.nextKind == 451) {
        val count = s.read(451); val n = count.int(); count.end();
        if n < 1 || n > 16384 then fail("invalid query table deleted field count")
        val removed = Vector.fill(n) {
          val item = s.read(453); val v = item.wide(255); item.end(); s.empty(454);
          xml("deletedField", Vector("name" -> v))
        }
        s.empty(452); xml("queryTableDeletedFields", Vector("count" -> n.toString), removed)
      }
      s.empty(450)
      xml(
        "queryTableRefresh",
        Vector(
          "nextId" -> next,
          "preserveSortFilterLayout" -> (opts & 1).toString,
          "fieldIdWrapped" -> ((opts >>> 3) & 1).toString,
          "headersInLastRefresh" -> ((opts >>> 4) & 1).toString,
          "minimumVersion" -> ((opts >>> 5) & 31).toString,
          "unboundColumnsLeft" -> left.toString,
          "unboundColumnsRight" -> right.toString
        ),
        Vector(xml("queryTableFields", Vector("count" -> size.toString), fs)) ++ del
      )
    }
    s.empty(448); s.eof()
    val root = xml("queryTable", attrs, refresh.toList).copy(scope =
      (<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>).scope
    )
    Right(uid.fold(root)(id => XlsbStyleUids.withRevision16(root, id, root = true)))

  def write(path: String, x: Elem): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    if x.label != "queryTable" then fail("expected queryTable")
    check(
      x,
      bools.toSet ++ Set("growShrinkType", "autoFormatId", "connectionId", "name") ++ XlsbStyleUids
        .revision16Keys(x),
      Set("queryTableRefresh")
    )
    if children(x).size > 1 then fail("duplicate queryTableRefresh")
    val growth = attr(x, "growShrinkType").fold(1)(grow.indexOf(_));
    if growth < 0 then fail("invalid query-table growth mode")
    val name = required(x, "name");
    if name.isEmpty || name.length > 255 then fail("invalid query-table name")
    Right(Biff12Out.encode { out =>
      def emit(k: Int)(f: Biff12Out => Unit) = out.record(k, Biff12Out.encode(f))
      val uid = x.attribute(XlsbStyleUids.revision16, "uid").map(_.text)
      out.bytes(get(XlsbStyleUids.prefixValue(uid, 0x1105)))
      emit(447) { c =>
        c.int((mask(x, bools, default) ^ (1 << 9)) | (growth << 6));
        c.short(number(x, "autoFormatId", max = 20)); c.int(number(x, "connectionId", min = 1));
        c.wideString(name)
      }
      children(x).foreach { r =>
        check(
          r,
          Set(
            "nextId",
            "minimumVersion",
            "preserveSortFilterLayout",
            "headersInLastRefresh",
            "fieldIdWrapped",
            "unboundColumnsLeft",
            "unboundColumnsRight"
          ),
          Set("queryTableFields", "queryTableDeletedFields")
        )
        val opts = (if bool(r, "preserveSortFilterLayout", true) then 7
                    else 0) | (if bool(r, "fieldIdWrapped") then 8
                               else 0) | (if bool(r, "headersInLastRefresh", true) then 16
                                          else 0) | (number(r, "minimumVersion", max = 31) << 5)
        emit(449) { c =>
          c.short(opts); c.int(number(r, "nextId", 1, max = 65535));
          c.short(number(r, "unboundColumnsLeft", max = 16383));
          c.short(number(r, "unboundColumnsRight", max = 16383))
        }
        val kids = children(r)
        if kids.map(_.label) != Vector("queryTableFields") && kids
            .map(_.label) != Vector("queryTableFields", "queryTableDeletedFields")
        then fail("invalid query-table refresh child order")
        kids.foreach { list =>
          val deleted = list.label == "queryTableDeletedFields";
          val tag = if deleted then "deletedField" else "queryTableField"
          check(list, Set("count"), Set(tag)); val rows = children(list); count(list, rows.size)
          if rows.size > 16384 || deleted && rows.isEmpty then
            fail("invalid query-table field count")
          emit(if deleted then 451 else 455)(_.int(rows.size))
          rows.foreach { q =>
            if deleted then {
              check(q, Set("name")); emit(453)(_.wideString(required(q, "name"))); out.record(454)
            } else
              check(q, fields.toSet ++ Set("id", "name", "tableColumnId"))
              val n = attr(q, "name")
              emit(457) { c =>
                c.int((mask(q, fields, 1) ^ 1) | (if n.nonEmpty then 16 else 0));
                c.int(number(q, "id", min = 1, max = 65535)); c.int(number(q, "tableColumnId"));
                n.foreach(c.wideString)
              };
              out.record(458)
          };
          out.record(if deleted then 452 else 456)
        };
        out.record(450)
      };
      out.record(448)
    })
