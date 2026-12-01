package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem

/** Shared dictionaries and grouping dictionaries use the same PCDI values and run framing. */
private[xlsb] object PivotCacheItems:
  def read(p: PivotPart)(s: p.Stream, itemCount: Int): Vector[Elem] =
    import p.*
    if itemCount < 0 || itemCount > 1048576 then fail("invalid pivot dictionary count")
    val items = Vector.newBuilder[Elem]; var seen = 0
    while seen < itemCount do
      val kind = s.nextKind
      if kind == 191 then
        val run = s.read(191);
        val item = Map(1 -> 21, 2 -> 24, 16 -> 23, 32 -> 25)
          .getOrElse(run.word(), fail("invalid pivot dictionary run type"));
        val size = run.int()
        if size <= 0 || size > itemCount - seen then fail("invalid pivot dictionary run length")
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
    items.result()

  def write(p: PivotPart)(o: Biff12Out, items: Vector[Elem]): Unit =
    import p.*
    def emit(kind: Int)(f: Biff12Out => Unit) = o.record(kind, Biff12Out.encode(f))
    items.foreach { e =>
      check(e, Set("v", "u", "f"))
      val (kind, data) = get(XlsbPivotValues.write(e))
      val mask = (if bool(e, "u") then 1 else 0) | (if bool(e, "f") then 2 else 0)
      if mask == 0 then o.record(kind, data)
      else emit(kind + 7) { c => c.bytes(data); c.short(mask); c.int(0) }
    };
