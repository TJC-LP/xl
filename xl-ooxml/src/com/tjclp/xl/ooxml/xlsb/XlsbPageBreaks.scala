package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.addressing.Row
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil

/** The RWBRK and COLBRK productions use the same BrtBrk wire layout. */
private[xlsb] object XlsbPageBreaks:
  // Excel accepts 1,026 breaks per axis. The BIFF12 header fields are limited to 1,023.
  val maxReadable = 1026
  val maxWritable = 1023

  final case class Entry(id: Int, min: Int, max: Int, manual: Boolean, pivot: Boolean):
    def valid: Boolean =
      id >= 0 && id <= Row.MaxIndex0 && min >= 0 && min <= max && max <= Row.MaxIndex0

  final case class Group(rows: Boolean, entries: Vector[Entry]):
    val begin: Int = if rows then 392 else 394
    def binary: Array[Byte] = Biff12Out.encode { o =>
      // MS-XLSB §§2.4.25, 2.4.197 require both header counts to match, even for mixed fMan flags.
      o.record(begin, Biff12Out.encode { p => p.int(entries.size); p.int(entries.size) })
      entries.foreach { e =>
        o.record(
          396,
          Biff12Out.encode { p =>
            p.int(e.id); p.int(e.min); p.int(e.max); p.int(if e.manual then 1 else 0);
            p.int(if e.pivot then 1 else 0)
          }
        )
      }
      o.record(begin + 1)
    }
    def xml: Elem =
      val breaks = entries.map(e =>
        XmlUtil.elem(
          "brk",
          "id" -> e.id.toString,
          "min" -> e.min.toString,
          "max" -> e.max.toString,
          "man" -> e.manual.toString,
          "pt" -> e.pivot.toString
        )()
      )
      XmlUtil.elem(
        if rows then "rowBreaks" else "colBreaks",
        "count" -> entries.size.toString,
        "manualBreakCount" -> entries.count(_.manual).toString
      )(breaks*)

  def entry(r: Biff12.Record): XLResult[Entry] = for
    id <- r.int(0)
    min <- r.int(4)
    max <- r.int(8)
    manual <- r.int(12)
    pivot <- r.int(16)
    e = Entry(id, min, max, manual == 1, pivot == 1)
    _ <- Either.cond(
      r.payloadSize == 20 && e.valid && (manual & ~1) == 0 && (pivot & ~1) == 0,
      (),
      r.invalid("invalid page break")
    )
  yield e

  def fromXml(e: Elem): Option[Group] =
    def main(n: Elem) = Option(n.namespace).forall(_ == XmlUtil.nsSpreadsheetML)
    def unsigned(n: Elem, k: String) =
      n.attribute(k).fold(Option(0))(_.text.toIntOption.filter(_ >= 0))
    def flag(n: Elem, k: String) = n.attribute(k).fold("0")(_.text) match
      case "false" | "0" => Some(false)
      case "true" | "1" => Some(true)
      case _ => None
    for
      _ <- Option.when(
        main(e) && Set("rowBreaks", "colBreaks")(e.label) &&
          e.attributes.asAttrMap.keySet.subsetOf(Set("count", "manualBreakCount"))
      )(())
      rows <- e.child.collect { case c: Elem => c }.toVector.traverse { c =>
        for
          _ <- Option.when(
            main(c) && c.label == "brk" && c.attributes.asAttrMap.keySet.subsetOf(
              Set("id", "min", "max", "man", "pt")
            ) && !c.child.exists(_.isInstanceOf[Elem])
          )(())
          id <- unsigned(c, "id"); min <- unsigned(c, "min"); max <- unsigned(c, "max")
          manual <- flag(c, "man"); pivot <- flag(c, "pt")
          b = Entry(id, min, max, manual, pivot) if b.valid
        yield b
      }
      if rows.size <= maxWritable && e
        .attribute("count")
        .forall(_.text.toIntOption.contains(rows.size)) &&
        e.attribute("manualBreakCount").forall(_.text.toIntOption.contains(rows.count(_.manual)))
    yield Group(e.label == "rowBreaks", rows)
