package com.tjclp.xl.ooxml.metadata

import java.io.{CharConversionException, InputStream, UnsupportedEncodingException}
import java.nio.charset.CharacterCodingException
import org.xml.sax.{Attributes, InputSource, SAXParseException}
import org.xml.sax.helpers.DefaultHandler

import scala.xml.Elem

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlSecurity

/**
 * The workbook fields needed for row lookup, sheet listings and display. Keep only the shallow
 * sheet directory and date system, in the shape consumed by the existing sheet selection and
 * metadata parsers. In particular, do not build a tree for a model's thousands of defined names.
 * Read through EOF for well-formedness and ZIP inflation checks even after finding the last sheet.
 */
private[xl] object WorkbookSheetHeader:
  private val nsRelationships =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  def read(input: InputStream): XLResult[Elem] =
    val path = "xl/workbook.xml"
    try
      val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
      val handler = new Directory
      parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(input)), handler)
      Right(handler.result())
    catch
      case e: SAXParseException =>
        Left(
          XLError.ParseError(
            path,
            s"XML parse error at line ${e.getLineNumber}, column ${e.getColumnNumber}: ${e.getMessage}"
          )
        )
      case e: org.xml.sax.SAXException => Left(XLError.ParseError(path, e.getMessage))
      // SAX can report decoding failures directly from its byte reader. Return a result so
      // the caller can still drain the guarded entry and give ZIP limits precedence.
      case e @ (_: UnsupportedEncodingException | _: CharConversionException |
          _: CharacterCodingException) =>
        Left(XLError.ParseError(path, Option(e.getMessage).getOrElse(e.toString)))

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Directory extends DefaultHandler:
    private var depth = 0
    private var inSheets = false
    private val children = Vector.newBuilder[Elem]
    private val tabs = Vector.newBuilder[Elem]

    override def startElement(uri: String, name: String, qn: String, attrs: Attributes): Unit =
      depth += 1
      def attr(key: String): String = Option(attrs.getValue(key)).getOrElse("")
      if depth == 2 then
        name match
          case "workbookPr" =>
            children += <workbookPr date1904={attr("date1904")}/>
          case "sheets" =>
            inSheets = true
            tabs.clear()
          case _ => ()
      else if depth == 3 && inSheets && name == "sheet" then
        val id = Option(attrs.getValue(nsRelationships, "id")).getOrElse("")
        tabs += <sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          name={attr("name")} sheetId={attr("sheetId")} state={attr("state")} r:id={id}/>

    override def endElement(uri: String, name: String, qn: String): Unit =
      if depth == 2 && inSheets then
        children += <sheets>{tabs.result()}</sheets>
        inSheets = false
      depth -= 1

    def result(): Elem = <workbook>{children.result()}</workbook>
