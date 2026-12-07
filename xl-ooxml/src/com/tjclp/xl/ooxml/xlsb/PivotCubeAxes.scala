package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem

/** OLAP field-list hierarchy settings and the ordered hierarchy indices on the pivot axes. */
private[xlsb] object PivotCubeAxes:
  val tags = Set("pivotHierarchies", "rowHierarchiesUsage", "colHierarchiesUsage")
  private val options = Vector(
    "outline",
    "multipleItemSelectionAllowed",
    "subtotalTop",
    "showInFieldList",
    "dragToRow",
    "dragToCol",
    "dragToPage",
    "dragOff",
    "dragToData",
    "includeNewItemsInFilter"
  )
  def read(p: PivotPart)(s: p.Stream): Elem =
    import p.*
    val kind = s.nextKind; val start = s.read(kind); val size = start.int()
    if size < 0 || size > 1048576 then fail("invalid pivot view hierarchy count")
    if kind == 316 then
      start.end()
      val xs = Vector.fill(size) {
        val c = s.read(318); val f = c.int(); val opt = c.word();
        val caption = Option.when((opt & 1) != 0)("caption" -> c.wide())
        c.end(); s.empty(319)
        xml("pivotHierarchy", flags(options, f ^ (8 | 512)) ++ caption)
      }
      s.empty(317); xml("pivotHierarchies", Vector("count" -> size.toString), xs)
    else
      val tag = if kind == 320 then "rowHierarchiesUsage" else "colHierarchiesUsage"
      val item = if kind == 320 then "rowHierarchyUsage" else "colHierarchyUsage"
      val rows = Vector.fill(size)(xml(item, Vector("hierarchyUsage" -> start.int().toString)))
      start.end(); s.empty(kind + 1); xml(tag, Vector("count" -> size.toString), rows)

  def write(p: PivotPart)(o: Biff12Out, e: Elem): Unit =
    import p.*
    def emit(k: Int)(f: Biff12Out => Unit) = o.record(k, Biff12Out.encode(f))
    val rows = children(e); count(e, rows.size)
    if rows.size > 1048576 then fail("invalid pivot view hierarchy count")
    e.label match
      case "pivotHierarchies" =>
        check(e, Set("count"), Set("pivotHierarchy")); emit(316)(_.int(rows.size))
        rows.foreach { r =>
          check(r, options.toSet + "caption"); val cap = attr(r, "caption")
          emit(318) { c =>
            c.int(mask(r, options, 248) ^ (8 | 512)); c.short(if cap.isDefined then 1 else 0);
            cap.foreach(c.wideString)
          }
          o.record(319)
        };
        o.record(317)
      case k =>
        val tag = if k == "rowHierarchiesUsage" then "rowHierarchyUsage" else "colHierarchyUsage"
        val code = if k == "rowHierarchiesUsage" then 320 else 322
        check(e, Set("count"), Set(tag));
        emit(code) { c =>
          c.int(rows.size);
          rows.foreach { v =>
            check(v, Set("hierarchyUsage")); required(v, "hierarchyUsage");
            c.int(number(v, "hierarchyUsage", min = -2))
          }
        }
        o.record(code + 1)
