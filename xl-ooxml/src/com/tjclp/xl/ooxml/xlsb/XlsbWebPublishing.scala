package com.tjclp.xl.ooxml.xlsb

import java.util.Locale

import scala.xml.Elem

import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil

/** The workbook's Web-page export preferences, MS-XLSB 2.4.871 and MS-OSHARED 2.2.1.4. */
private[xl] object XlsbWebPublishing:
  final case class Settings private[XlsbWebPublishing] (
    flags: Int,
    screen: Int,
    dpi: Int,
    codePage: Long
  )

  private val screens = Vector(
    "544x376",
    "640x480",
    "720x512",
    "800x600",
    "1024x768",
    "1152x882",
    "1152x900",
    "1280x1024",
    "1600x1200",
    "1800x1440",
    "1920x1200"
  )
  private val switches =
    Vector("css" -> 1, "thicket" -> 2, "longFileNames" -> 4, "vml" -> 16, "allowPng" -> 32)
  private val attributes =
    switches.map(_._1).toSet ++ Set("targetScreenSize", "dpi", "codePage", "characterSet")
  private val aliases = Map(
    "utf-8" -> 65001,
    "utf8" -> 65001,
    "utf-16le" -> 1200,
    "utf-16be" -> 1201,
    "us-ascii" -> 20127,
    "ascii" -> 20127,
    "shift_jis" -> 932,
    "shift-jis" -> 932,
    "gbk" -> 936,
    "gb2312" -> 936,
    "big5" -> 950,
    "gb18030" -> 54936,
    "koi8-r" -> 20866,
    "koi8-u" -> 21866,
    "iso-2022-jp" -> 50220,
    "euc-jp" -> 51932,
    "euc-kr" -> 51949,
    "iso-8859-15" -> 28605,
    "iso-8859-13" -> 28603
  )
  private def charsetPage(name: String): Option[Long] =
    val key = name.trim.toLowerCase(Locale.ROOT)
    aliases.get(key).map(_.toLong).orElse {
      if key.startsWith("windows-") then
        key.drop(8).toIntOption.filter(n => (1250 to 1258).contains(n) || n == 874).map(_.toLong)
      else if key.startsWith("iso-8859-") then
        key.drop(9).toIntOption.filter(n => n >= 1 && n <= 9).map(n => 28590L + n)
      else None
    }

  /** Unsupported XML settings remain visible to the conversion loss inventory. */
  def fromXml(e: Elem): Option[Settings] =
    def attr(name: String) = e.attribute(name).map(_.text)
    def flag(name: String, bit: Int): Option[Int] = attr(name) match
      case Some("true" | "1") => Some(bit)
      case Some("false" | "0") => Some(0)
      case None => Some(bit & 7)
      case _ => None
    for
      _ <- Option.when(
        e.label == "webPublishing" && e.attributes.asAttrMap.keySet.subsetOf(attributes) &&
          !e.child.exists(_.isInstanceOf[Elem])
      )(())
      flags <- switches.foldLeft(Option(0)) { case (acc, (label, bit)) =>
        acc.flatMap(n => flag(label, bit).map(_ | n))
      }
      screen = screens.indexOf(attr("targetScreenSize").getOrElse("800x600"))
      if screen >= 0
      dpi <- attr("dpi").getOrElse("96").toIntOption.filter(n => n >= 19 && n <= 480)
      code <- attr("codePage").getOrElse("0").toLongOption.filter(n => n >= 0 && n <= 0xffffffffL)
      encoding <- attr("characterSet").fold(Option(code))(charsetPage)
      if attr("codePage").isEmpty || code == encoding
    yield Settings(flags, screen, dpi, encoding)

  def read(r: Biff12.Record): XLResult[Settings] =
    for
      _ <- Either.cond(r.payloadSize == 11, (), r.invalid("invalid web publishing record length"))
      flags <- r.byte(0)
      screen <- r.byte(2)
      dpi <- r.int(3)
      code <- r.int(7)
      _ <- Either.cond(
        screen < screens.size && dpi >= 19 && dpi <= 480,
        (),
        r.invalid("invalid web publishing screen or DPI")
      )
    yield Settings(flags & 0x37, screen, dpi, Integer.toUnsignedLong(code))

  def xml(s: Settings, root: Elem): Elem =
    val flags = switches.map((name, bit) => name -> (if (s.flags & bit) != 0 then "1" else "0"))
    XmlUtil
      .elem(
        "webPublishing",
        (flags ++ Vector(
          "targetScreenSize" -> screens(s.screen),
          "dpi" -> s.dpi.toString,
          "codePage" -> s.codePage.toString
        ))*
      )()
      .copy(scope = root.scope)

  def frame(s: Settings): Array[Byte] = Biff12Out.encode { out =>
    out.record(
      553,
      Biff12Out.encode { fields =>
        fields.short(s.flags)
        fields.byte(s.screen)
        fields.int(s.dpi)
        fields.int(s.codePage.toInt)
      }
    )
  }
