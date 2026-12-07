package com.tjclp.xl.addressing

/**
 * Excel's structural (insert/delete) geometry for an inclusive grid axis. Absolute anchors move
 * with their target. A partial deletion contracts a range to its surviving endpoints.
 */
private[xl] object GridAxisShift:
  def point(p: Int, at: Int, delta: Int, max: Int): Option[Int] =
    if delta >= 0 then
      val n = if p >= at then p.toLong + delta else p.toLong
      Option.when(n <= max)(n.toInt)
    else if p < at then Some(p)
    else if p.toLong < at.toLong - delta then None
    else Some((p.toLong + delta).toInt)

  def interval(s: Int, e: Int, at: Int, delta: Int, max: Int): Option[(Int, Int)] =
    if delta >= 0 then
      val ns = if s >= at then s.toLong + delta else s.toLong
      val ne = if e >= at then e.toLong + delta else e.toLong
      Option.when(ns <= max)((ns.toInt, ne.min(max.toLong).toInt))
    else
      val end = at.toLong - delta
      val ns = if s < at then s else if s < end then at else (s.toLong + delta).toInt
      val ne = if e < at then e else if e < end then at - 1 else (e.toLong + delta).toInt
      Option.when(ns <= ne)(ns -> ne)
