package com.tjclp.xl.io.streaming

import java.io.{FilterInputStream, InputStream, OutputStream}
import org.xml.sax.{Attributes, InputSource, SAXException}
import org.xml.sax.helpers.DefaultHandler

import com.tjclp.xl.cells.ArrayMode
import com.tjclp.xl.ooxml.{FormulaKindCodec, XmlSecurity}

/**
 * The projection used by SheetMetadataPart.parse, read without building a DOM. Metadata is
 * optional. A syntax error invalidates the whole index, but must not mask a ZIP limit in its tail.
 */
private[io] object SaxCellMetadata:
  def read(in: InputStream, index: DynamicCellIndex): Unit =
    val shield = new FilterInputStream(in):
      override def close(): Unit = ()
    val source = XmlSecurity.stripLeadingDoctypeStream(shield)
    try
      XmlSecurity
        .secureSaxParserFactory()
        .newSAXParser()
        .parse(InputSource(source), new Handler(index))
      index.finish()
    catch
      case _: SAXException | _: java.io.CharConversionException |
          _: java.io.UnsupportedEncodingException =>
        in.transferTo(OutputStream.nullOutputStream())
        ()

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Handler(index: DynamicCellIndex) extends DefaultHandler:
    private var depth = 0
    private var typesSeen = false
    private var variantsSeen = false
    private var cellsSeen = false
    private var section = ""
    private var t = 0
    private var v = -1
    private var cm = 0
    private var inBlock = false
    private var propertiesSeen = false

    override def startElement(uri: String, name: String, qName: String, a: Attributes): Unit =
      def attr(key: String) = Option(a.getValue(key))
      depth += 1
      if depth == 2 then
        section = name match
          case "metadataTypes" if !typesSeen =>
            typesSeen = true
            name
          case "futureMetadata" if !variantsSeen && attr("name").contains("XLDAPR") =>
            variantsSeen = true
            name
          case "cellMetadata" if !cellsSeen =>
            cellsSeen = true
            name
          case _ => ""
      else if depth == 3 then
        if section == "metadataTypes" && name == "metadataType" then
          t += 1
          if attr("name").contains("XLDAPR") then index.markType(t)
        if name == "bk" then
          inBlock = true
          propertiesSeen = false
          if section == "futureMetadata" then v += 1
          if section == "cellMetadata" then cm += 1
      else if inBlock then
        if section == "futureMetadata" && name == "dynamicArrayProperties" && !propertiesSeen then
          propertiesSeen = true
          if attr("fDynamic").exists(FormulaKindCodec.parseBoolean) then
            val collapsed = attr("fCollapsed").exists(FormulaKindCodec.parseBoolean)
            index.markDynamic(v, ArrayMode.Dynamic(collapsed))
        if section == "cellMetadata" && depth == 4 && name == "rc" then
          for
            kind <- attr("t").flatMap(_.trim.toIntOption)
            value <- attr("v").flatMap(_.trim.toIntOption)
          do index.addCellRecord(cm, kind, value)

    override def endElement(uri: String, name: String, qName: String): Unit =
      if depth == 3 then inBlock = false
      depth -= 1
