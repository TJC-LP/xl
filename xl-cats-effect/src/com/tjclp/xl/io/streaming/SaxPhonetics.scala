package com.tjclp.xl.io.streaming

import org.xml.sax.{Attributes, SAXException}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.ooxml.{PhoneticXml, XmlSecurity}

/**
 * Per-string SAX state; only ruby fragments are buffered. A guide's t elements never contribute to
 * the display value. The DOM and streaming readers use the same range and style decoder.
 */
private[xl] final class SaxPhonetics(
  resolve: com.tjclp.xl.richtext.RichText => com.tjclp.xl.richtext.RichText = identity
):
  private val xml = new StringBuilder
  private var depth = 0
  def reset(): Unit = { xml.clear(); depth = 0 }
  def start(name: String, attrs: Attributes): Boolean =
    if depth == 0 && name != "rPh" && name != "phoneticPr" then false
    else
      val known = name match
        case "rPh" => Vector("sb", "eb")
        case "phoneticPr" => Vector("fontId", "type", "alignment")
        case _ => Vector.empty
      xml.append('<').append(name)
      known.foreach(k =>
        Option(attrs.getValue(k)).foreach(v =>
          xml.append(' ').append(k).append("=\"").append(scala.xml.Utility.escape(v)).append('"')
        )
      )
      xml.append('>'); depth += 1; true
  def chars(ch: Array[Char], start: Int, length: Int): Boolean =
    if depth == 0 then false
    else { xml.append(scala.xml.Utility.escape(String.valueOf(ch, start, length))); true }
  def end(name: String): Boolean =
    if depth == 0 then false else { xml.append("</").append(name).append('>'); depth -= 1; true }
  def annotate(value: CellValue): CellValue =
    if xml.isEmpty then value
    else
      val e = XmlSecurity
        .parseSafe("<si>" + xml.toString + "</si>", "phonetic string")
        .fold(x => throw new SAXException(x.message), identity)
      PhoneticXml.attach(e, value).fold(x => throw new SAXException(x), identity) match
        case CellValue.RichText(t) => CellValue.RichText(resolve(t))
        case v => v
