package com.tjclp.xl.ooxml.xlsb

import scala.util.Try
import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.styles.fill.PatternType
import com.tjclp.xl.styles.font.Underline

/**
 * Encode the SpreadsheetML style component fields of MS-XLSB §2.1.7.50 to an individual binary
 * record payload. Report XML properties without native counterparts to conversion.
 */
private[xlsb] object XlsbStyleBinary:
  import XlsbStyleXml.*

  def encode(path: String, s: Section, e: Elem): XLResult[(Array[Byte], Vector[String])] =
    boundary:
      val losses = Vector.newBuilder[String]
      def bad(reason: String): Nothing = break(Left(XLError.ParseError(path, reason)))
      def unsupported(reason: String): Unit = { losses += s"${s.xml}: $reason"; () }
      def kids(x: Elem): Vector[Elem] = x.child.collect { case c: Elem => c }.toVector
      def spreadsheet(e: Elem): Boolean = Option(e.namespace).forall(ns =>
        ns.isEmpty || ns == com.tjclp.xl.ooxml.XmlUtil.nsSpreadsheetML || ns == "http://purl.oclc.org/ooxml/spreadsheetml/main"
      )
      def child(x: Elem, tag: String) = kids(x).find(c => c.label == tag && spreadsheet(c))
      def attr(x: Elem, k: String) = x.attribute(k).map(_.text)
      def string(x: Elem, k: String, default: String = "") = attr(x, k).getOrElse(default)
      def integer(x: Elem, k: String, default: Int = 0, hi: Int = 65535): Int =
        attr(x, k).fold(default)(v =>
          v.toIntOption.filter(n => n >= 0 && n <= hi).getOrElse(bad(s"invalid $k=$v"))
        )
      def num(x: Elem, k: String, default: Double = 0.0): Double =
        attr(x, k).fold(default)(v =>
          v.toDoubleOption.filter(_.isFinite).getOrElse(bad(s"invalid $k=$v"))
        )
      def flag(x: Elem, k: String, default: Boolean = false): Boolean =
        attr(x, k).map(_.trim).fold(default) {
          case "0" | "false" => false; case "1" | "true" => true;
          case v => bad(s"invalid Boolean $k=$v")
        }
      def tagOn(x: Elem, k: String) = child(x, k).exists(n => flag(n, "val", true))
      def allowed(x: Elem, attrs: Set[String], children: Set[String] = Set.empty): Unit =
        x.attributes.asAttrMap.keysIterator
          .filterNot(attrs)
          .foreach(a => unsupported(s"${x.label}/@$a"))
        kids(x)
          .filterNot(n => children(n.label) && spreadsheet(n))
          .foreach(n =>
            unsupported(
              s"${x.label}/${if spreadsheet(n) then n.label else s"{${n.namespace}}${n.label}"}"
            )
          )
      def argb(v: String): Int =
        val raw = v.stripPrefix("#")
        val full = if raw.length == 6 then "FF" + raw else raw
        if full.length != 8 then bad(s"invalid RGB color $v")
        Try(Integer.parseUnsignedInt(full, 16)).getOrElse(bad(s"invalid RGB color $v"))
      def putRgb(p: Biff12Out, n: Int): Unit = {
        p.byte(n >>> 16); p.byte(n >>> 8); p.byte(n); p.byte(n >>> 24)
      }
      def ink(p: Biff12Out, node: Option[Elem]): Unit = node match
        case None => p.long(0)
        case Some(c) =>
          allowed(c, Set("rgb", "theme", "indexed", "auto", "tint"))
          val sources = Vector("rgb", "theme", "indexed", "auto").filter(k => attr(c, k).isDefined)
          if sources.size > 1 then unsupported(s"ambiguous ${c.label} color")
          val tint = num(c, "tint")
          if tint < -1 || tint > 1 then bad("tint outside [-1,1]")
          val (typ, idx, rgb) = sources.headOption match
            case Some("rgb") => (5, 0, argb(string(c, "rgb")))
            case Some("theme") => (6, integer(c, "theme", 0, 11), 0)
            case Some("indexed") => (2, integer(c, "indexed", 0, 255), 0)
            case _ => (0, 0, 0)
          p.byte(typ); p.byte(idx);
          p.short(math.round(tint * (if tint < 0 then 32768 else 32767)).toInt); putRgb(p, rgb)
      val bytes = Biff12Out.encode { p =>
        s match
          case `fonts` =>
            val options = Set(
              "name",
              "sz",
              "family",
              "charset",
              "scheme",
              "color",
              "u",
              "b",
              "i",
              "strike",
              "outline",
              "shadow",
              "condense",
              "extend",
              "vertAlign"
            )
            allowed(e, Set.empty, options)
            kids(e).filterNot(_.label == "color").foreach(allowed(_, Set("val")))
            val size = child(e, "sz").fold(11.0)(num(_, "val")); val twips = math.round(size * 20)
            if twips < 20 || twips > 8191 then bad("invalid font height")
            if twips / 20.0 != size then unsupported("fractional twip font size")
            val bold = tagOn(e, "b");
            val fontFlags = Vector(
              "i" -> 2,
              "strike" -> 8,
              "outline" -> 16,
              "shadow" -> 32,
              "condense" -> 64,
              "extend" -> 128
            ).collect { case (t, f) if tagOn(e, t) => f }.sum
            val script = child(e, "vertAlign").map(string(_, "val")).getOrElse("baseline") match
              case "superscript" => 1;
              case "subscript" => 2;
              case "baseline" => 0;
              case x => bad(s"unknown font script $x")
            val u = child(e, "u").map(n => string(n, "val", "single")).getOrElse("none")
            val underline = Underline
              .fromToken(u)
              .flatMap(v =>
                XlsbStyleRecords.underlines.collectFirst { case (id, x) if x == v => id }
              )
              .getOrElse(bad(s"unknown underline $u"))
            val scheme = child(e, "scheme").map(string(_, "val")).getOrElse("none") match
              case "none" => 0;
              case "major" => 1;
              case "minor" => 2;
              case x => bad(s"unknown font scheme $x")
            val name = child(e, "name").map(n => string(n, "val")).getOrElse("Calibri")
            if name.isEmpty || name.length > 31 then bad("invalid font name")
            p.short(twips.toInt); p.short(fontFlags); p.short(if bold then 700 else 400);
            p.short(script); p.byte(underline)
            p.byte(child(e, "family").fold(0)(integer(_, "val", 0, 5)));
            p.byte(child(e, "charset").fold(0)(integer(_, "val", 0, 255))); p.byte(0)
            ink(p, child(e, "color")); p.byte(scheme); p.wideString(name)
          case `fills` =>
            allowed(e, Set.empty, Set("patternFill", "gradientFill"))
            child(e, "gradientFill") match
              case Some(g) =>
                allowed(g, Set("type", "degree", "left", "right", "top", "bottom"), Set("stop"))
                val kind = string(g, "type", "linear") match
                  case "linear" => 0;
                  case "path" => 1;
                  case x => bad(s"invalid gradient $x")
                p.int(40); p.long(0); p.long(0); p.int(kind)
                Vector("degree", "left", "right", "top", "bottom").foreach(k => p.double(num(g, k)))
                val stops = kids(g).filter(_.label == "stop"); p.int(stops.size)
                stops.foreach { stop =>
                  allowed(stop, Set("position"), Set("color")); ink(p, child(stop, "color"));
                  p.double(num(stop, "position"))
                }
              case None =>
                val pattern = child(e, "patternFill")
                pattern.foreach(allowed(_, Set("patternType"), Set("fgColor", "bgColor")))
                val t = pattern.map(string(_, "patternType", "none")).getOrElse("none")
                val index = PatternType
                  .fromToken(t)
                  .map(XlsbStyleRecords.patterns.indexOf(_))
                  .getOrElse(bad(s"unknown fill pattern $t"))
                p.int(index); ink(p, pattern.flatMap(child(_, "fgColor")));
                ink(p, pattern.flatMap(child(_, "bgColor"))); p.bytes(new Array[Byte](48))
          case `borders` =>
            allowed(
              e,
              Set("diagonalDown", "diagonalUp", "outline"),
              Set("left", "right", "top", "bottom", "diagonal")
            )
            if !flag(e, "outline", true) then unsupported("border outline=false")
            p.byte(
              (if flag(e, "diagonalDown") then 1 else 0) | (if flag(e, "diagonalUp") then 2 else 0)
            )
            Vector("top", "bottom", "left", "right", "diagonal").foreach { tag =>
              val side = child(e, tag); side.foreach(allowed(_, Set("style"), Set("color")))
              val line = side.map(string(_, "style", "none")).getOrElse("none")
              val id = borderStyles.indexOf(line); if id < 0 then bad(s"invalid border style $line")
              p.short(id); ink(p, side.flatMap(child(_, "color")))
            }
          case `formats` =>
            allowed(e, Set("numFmtId", "formatCode"))
            val id = integer(e, "numFmtId"); val code = string(e, "formatCode")
            if code.isEmpty || code.length > 255 then bad("invalid number format string")
            p.short(id); p.wideString(code)
          case `masters` | `cells` =>
            val master = s == masters
            allowed(
              e,
              Set(
                "xfId",
                "numFmtId",
                "fontId",
                "fillId",
                "borderId",
                "pivotButton",
                "quotePrefix"
              ) ++ applies,
              Set("alignment", "protection")
            )
            p.short(if master then 65535 else integer(e, "xfId"))
            Vector("numFmtId", "fontId", "fillId", "borderId").foreach(k => p.short(integer(e, k)))
            val align = child(e, "alignment")
            align.foreach(
              allowed(
                _,
                Set(
                  "horizontal",
                  "vertical",
                  "textRotation",
                  "indent",
                  "wrapText",
                  "justifyLastLine",
                  "shrinkToFit",
                  "readingOrder"
                )
              )
            )
            val h =
              horizontal.indexOf(align.map(string(_, "horizontal", "general")).getOrElse("general"))
            val v = vertical.indexOf(align.map(string(_, "vertical", "bottom")).getOrElse("bottom"))
            if h < 0 || v < 0 then bad("invalid cell alignment")
            val rot = align.fold(0)(integer(_, "textRotation", 0, 255));
            if rot > 180 && rot != 255 then bad("invalid rotation")
            p.byte(rot); p.byte(align.fold(0)(integer(_, "indent", 0, 250)))
            p.byte(
              h | v << 3 | (if align.exists(flag(_, "wrapText")) then 64
                            else 0) | (if align.exists(flag(_, "justifyLastLine")) then 128 else 0)
            )
            val protection = child(e, "protection");
            protection.foreach(allowed(_, Set("locked", "hidden")))
            p.byte(
              (if align.exists(flag(_, "shrinkToFit")) then 1 else 0) | (align.fold(0)(
                integer(_, "readingOrder", 0, 2)
              ) << 2) |
                (if protection.forall(flag(_, "locked", true)) then 16
                 else 0) | (if protection.exists(flag(_, "hidden")) then 32 else 0) |
                (if flag(e, "pivotButton") then 64 else 0) | (if flag(e, "quotePrefix") then 128
                                                              else 0)
            )
            val default = master || attr(e, "xfId").isEmpty
            p.short(applies.zipWithIndex.collect {
              case (k, i) if flag(e, k, default) != master => 1 << i
            }.sum)
          case `names` =>
            val uid = e.attributes.asAttrMap.keys
              .filter(k =>
                k.endsWith(":uid") && e.scope.getURI(k.takeWhile(_ != ':')) == XlsbStyleUids.ns
              )
              .toSet
            allowed(e, Set("name", "xfId", "builtinId", "iLevel", "hidden", "customBuiltin") ++ uid)
            val builtin = attr(e, "builtinId").isDefined
            val name = com.tjclp.xl.ooxml.XmlUtil.decodeXstring(string(e, "name"));
            if name.isEmpty || name.length > 255 then bad("invalid named style")
            p.int(integer(e, "xfId"));
            p.short(
              (if builtin then 1 else 0) | (if flag(e, "hidden") then 2
                                            else 0) | (if flag(e, "customBuiltin") then 4 else 0)
            )
            p.byte(integer(e, "builtinId", 0, 255)); p.byte(integer(e, "iLevel", 255, 255));
            p.wideString(name)
          case `indexed` => allowed(e, Set("rgb")); putRgb(p, argb(string(e, "rgb")) & 0xffffff)
          case _ => bad("unknown style section")
      }
      Right(bytes -> losses.result().distinct)
