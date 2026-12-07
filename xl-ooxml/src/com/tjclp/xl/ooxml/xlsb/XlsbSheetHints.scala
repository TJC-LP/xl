package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Workbook smart-tag preferences and the sheet's phonetic display settings. */
private[xl] object XlsbSheetHints:
  private val shows = Vector("all", "noIndicator", "none")
  private val types = Vector("halfwidthKatakana", "fullwidthKatakana", "Hiragana", "noConversion")
  private val alignments = Vector("noControl", "left", "center", "distributed")

  def read(path: String, bytes: Array[Byte], sheet: Boolean): XLResult[Option[Elem]] =
    Biff12.fold(
      path,
      bytes,
      if sheet then 129 else 131,
      if sheet then 130 else 132,
      Option.empty[Elem]
    ) { (found, r) =>
      if !sheet && r.kind == 154 then
        r.byte(0).flatMap { f =>
          shows
            .lift((f >>> 1) & 3)
            .toRight(r.invalid("invalid smart tag display"))
            .map(mode =>
              Some(
                XmlUtil.elem(
                  "smartTagPr",
                  "embed" -> (if (f & 1) != 0 then "1" else "0"),
                  "show" -> mode
                )()
              )
            )
        }
      else if sheet && r.kind == 537 then
        for
          lo <- r.byte(0); hi <- r.byte(1); typ <- r.int(2); alignment <- r.int(6)
          t <- types.lift(typ).toRight(r.invalid("invalid phonetic type"))
          a <- alignments.lift(alignment).toRight(r.invalid("invalid phonetic alignment"))
        yield Some(
          XmlUtil.elem(
            "phoneticPr",
            "fontId" -> (lo | (hi << 8)).toString,
            "type" -> t,
            "alignment" -> a
          )()
        )
      else Right(found)
    }

  def record(e: Elem, sheet: Boolean): XLResult[Array[Byte]] =
    def attr(n: String, d: String) = e.attribute(n).map(_.text).getOrElse(d)
    if sheet then
      for
        font <- attr("fontId", "0").toIntOption
          .filter(i => i >= 0 && i <= 65535)
          .toRight(XLError.InvalidWorkbook("invalid phonetic font"))
        t = types.indexOf(attr("type", "fullwidthKatakana"))
        a = alignments.indexOf(attr("alignment", "left"))
        _ <- Either.cond(t >= 0 && a >= 0, (), XLError.InvalidWorkbook("invalid phonetic settings"))
      yield Biff12Out.encode(
        _.record(537, Biff12Out.encode { p => p.short(font); p.int(t); p.int(a) })
      )
    else
      val mode = shows.indexOf(attr("show", "all"))
      val embed = attr("embed", "0")
      Either.cond(
        mode >= 0 && Set("0", "false", "1", "true")(embed),
        Biff12Out.encode(
          _.record(
            154,
            Biff12Out.encode(
              _.byte((mode << 1) | (if embed == "1" || embed == "true" then 1 else 0))
            )
          )
        ),
        XLError.InvalidWorkbook("invalid smart tag settings")
      )
