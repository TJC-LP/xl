package com.tjclp.xl.ooxml.xlsb

import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlUtil

/** Delimited and fixed-width text import instructions, MS-XLSB §2.5.40–41. */
private[xlsb] object XlsbTextQuery:
  private val platforms = Vector("mac", "win", "dos")
  private val delimiters = Vector("delimited", "tab", "space", "comma", "semicolon", "consecutive")
  private val qualifiers = Vector("doubleQuote", "singleQuote", "none")
  private val columns =
    Vector("general", "text", "MDY", "DMY", "YMD", "MYD", "DYM", "YDM", "skip", "EMD")
  // ECTxtWizData.iCpidNew is a 10-bit Office identifier, not a Windows code page.
  private val codePages = Map(
    98 -> 65001,
    82 -> 437,
    14 -> 1250,
    29 -> 1251,
    37 -> 1253,
    95 -> 1254,
    43 -> 1255,
    7 -> 1256,
    10 -> 1257,
    100 -> 1258,
    72 -> 932,
    16 -> 936,
    73 -> 949,
    19 -> 950,
    104 -> 28591,
    866 -> 866
  )
  private val codeIds = codePages.map(_.swap)
  private def encodeDelimiter(s: String): String =
    val c = s.charAt(0).toInt
    if c < 32 || c >= 0xd800 && c <= 0xdfff || c >= 0xfffe then f"_x${c}%04X_" else s
  def read(r: Biff12.Record): XLResult[Elem] = boundary:
    val p = new PivotPart(r.location, e => break(Left(e))); import p.*
    val c = new Cursor(r); val f = c.int(); val cp = (f >>> 2) & 1023;
    val platform = platforms.lift(f & 3).getOrElse(fail("unknown text query platform"))
    val encoding = Option.when(cp >= 3)(
      "codePage" -> codePages
        .getOrElse(cp, fail(s"unknown Office text import code page $cp"))
        .toString
    )
    val custom = c.word().toChar.toString; val start = c.int(); val dec = c.byte().toChar.toString;
    val group = c.byte().toChar.toString; val path = c.wide(); c.end()
    val q = qualifiers(((f >>> 18) & 3).min(2))
    Right(
      xml(
        "textPr",
        flags(delimiters, f >>> 12) ++ Vector(
          "sourceFile" -> path,
          "fileType" -> platform,
          "prompt" -> ((f >>> 21) & 1).toString,
          "firstRow" -> start.toString,
          "qualifier" -> q,
          "decimal" -> encodeDelimiter(dec),
          "thousands" -> encodeDelimiter(group)
        ) ++
          Option.when((f & (1 << 22)) != 0)(
            "delimiter" -> encodeDelimiter(custom)
          ) ++ encoding
      )
    )
  def field(r: Biff12.Record): XLResult[Elem] = boundary:
    val p = new PivotPart(r.location, e => break(Left(e))); import p.*
    val c = new Cursor(r);
    val typ = columns.lift(c.int()).getOrElse(fail("invalid text query column type"));
    val at = c.unsigned(); c.end()
    Right(xml("textField", Vector("type" -> typ, "position" -> at)))
  def write(path: String, e: Elem): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, err => break(Left(err))); import p.*
    check(
      e,
      delimiters.toSet ++ Set(
        "sourceFile",
        "firstRow",
        "codePage",
        "fileType",
        "prompt",
        "qualifier",
        "decimal",
        "thousands",
        "delimiter"
      ),
      Set("textFields")
    )
    val platform = platforms.indexOf(attr(e, "fileType").getOrElse("win"))
    if platform < 0 then fail("unsupported text import platform")
    val cp =
      attr(e, "codePage").map(v => v.toIntOption.getOrElse(fail("invalid text query code page")))
    val platformPage = Vector(10000, 1252, 850)(platform)
    val encoded = cp
      .filter(_ != platformPage)
      .map(n => codeIds.getOrElse(n, fail(s"unsupported text import code page $n")))
      .getOrElse(platform)
    val qualifier = qualifiers.indexOf(attr(e, "qualifier").getOrElse("doubleQuote"));
    if qualifier < 0 then fail("invalid text query qualifier")
    def single(k: String, default: String, max: Int): Int =
      val s = XmlUtil.decodeXstring(attr(e, k).getOrElse(default))
      if s.length != 1 || s(0).toInt > max then fail(s"unrepresentable text query $k")
      s(0).toInt
    val lists = children(e);
    if lists.size != 1 then fail("binary text queries require a textFields collection")
    val list = lists(0); check(list, Set("count"), Set("textField")); val entries = children(list);
    count(list, entries.size)
    if entries.isEmpty || entries.size > 16384 then fail("invalid text query column count")
    val source = attr(e, "sourceFile").getOrElse("")
    if source.isEmpty && !bool(e, "prompt", true) then
      fail("text query with no source file must prompt")
    Right(Biff12Out.encode { out =>
      val f = platform | (encoded << 2) | (mask(
        e,
        delimiters,
        3
      ) << 12) | (qualifier << 18) | (1 << 20) | (if bool(e, "prompt", true) then 1 << 21
                                                  else 0) | (if attr(e, "delimiter").isDefined then
                                                               1 << 22
                                                             else 0)
      out.record(
        538,
        Biff12Out.encode { c =>
          c.int(f); c.short(attr(e, "delimiter").fold(0)(_ => single("delimiter", "", 65535)));
          c.int(number(e, "firstRow", 1, 1, 99999999)); c.byte(single("decimal", ".", 255));
          c.byte(single("thousands", ",", 255)); c.wideString(source)
        }
      )
      out.record(540, Biff12Out.encode(_.int(entries.size)))
      entries.foreach { x =>
        check(x, Set("type", "position"));
        val t = columns.indexOf(attr(x, "type").getOrElse("general"));
        if t < 0 then fail("invalid text query column type")
        out.record(542, Biff12Out.encode { c => c.int(t); c.int(number(x, "position")) })
      };
      out.record(541); out.record(539)
    })
