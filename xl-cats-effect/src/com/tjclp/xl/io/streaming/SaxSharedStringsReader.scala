package com.tjclp.xl.io.streaming

import java.io.{InputStream, IOException, UncheckedIOException}

import org.xml.sax.{Attributes, InputSource}
import org.xml.sax.helpers.DefaultHandler
import scala.collection.mutable
import scala.xml.Utility
import com.tjclp.xl.ooxml.{SSTEntry, SharedStrings, XmlSecurity, XmlUtil}
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.styles.font.Font

/**
 * SAX-based shared-strings reader.
 *
 * Parses xl/sharedStrings.xml incrementally so streaming reads only materialize the final SST
 * entries, not the full XML payload and a DOM tree.
 */
object SaxSharedStringsReader:
  @SuppressWarnings(Array("org.wartremover.warts.Null"))
  private final class ParseFailure(message: String)
      extends RuntimeException(message, null, false, false)

  def parse(stream: InputStream): Either[String, SharedStrings] =
    parseEntries(stream).map(_.indexed)

  // Row scans only follow numeric references. Build the reverse index solely for callers
  // of the full table API, which also supports looking up a string by its text.
  private[io] final case class Entries(strings: Vector[SSTEntry], totalCount: Int):
    def indexed: SharedStrings =
      // EXACT keys, matching SharedStrings.fromXml (GH-289): no Unicode normalization
      val indexMap = strings.iterator.zipWithIndex.map { case (entry, idx) =>
        val key = entry match
          case Left(text) => text
          case Right(richText) => richText.toPlainText
        key -> idx
      }.toMap

      SharedStrings(strings, indexMap, totalCount)

  private[io] def parseEntries(stream: InputStream): Either[String, Entries] =
    val entries = Vector.newBuilder[SSTEntry]
    foreachEntry(stream)(e => entries += e).map { count =>
      val strings = entries.result()
      Entries(strings, count.getOrElse(strings.size))
    }

  /** Decode exactly one entry at a time. The declared count is informational, never a size hint. */
  private[io] def foreachEntry(stream: InputStream)(
    emit: SSTEntry => Unit
  ): Either[String, Option[Int]] =
    try
      // GH-350: shared hardening + benign-doctype strip, matching the in-memory parseSafe path
      val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
      val handler = new SharedStringsHandler(entry =>
        try emit(entry)
        catch case e: IOException => throw new UncheckedIOException(e)
      )
      parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(stream)), handler)
      Right(handler.result())
    catch
      // A failed scratch write must retain its path and original I/O exception.
      case e: UncheckedIOException => throw e.getCause
      case err: ParseFailure => Left(err.getMessage)
      // GH-640: a stream that refused to be read further (a ZIP-bomb limit) is not a malformed
      // table — the refusal is the caller's to classify, so it passes through as raised
      case limit: ZipEntryGuard.LimitExceeded => throw limit
      case err: Exception =>
        Left(Option(err.getMessage).getOrElse(err.getClass.getSimpleName))

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private class SharedStringsHandler(emit: SSTEntry => Unit) extends DefaultHandler:
    private var totalCount: Option[Int] = None

    private var inSi = false
    private var inRun = false
    private val ruby = new SaxPhonetics
    private var inPlainText = false
    private var inRunText = false
    private var runPropsDepth = 0

    private val textBuffer = new StringBuilder
    private val plainTextBuffer = new StringBuilder
    private var plainTextSeen = false

    private val currentRuns = mutable.ArrayBuffer.empty[TextRun]
    private val currentRunText = new StringBuilder
    private var currentRunTextSeen = false
    private val currentRunRPrXml = new StringBuilder
    private var currentRunRawRPr: Option[String] = None

    def result(): Option[Int] =
      if inSi then fail("Unexpected end of xl/sharedStrings.xml while parsing <si>")
      totalCount

    override def startElement(
      uri: String,
      localName: String,
      qName: String,
      attributes: Attributes
    ): Unit =
      val name = elementName(localName, qName)

      if inSi && ruby.start(name, attributes) then ()
      else if runPropsDepth > 0 then
        runPropsDepth += 1
        appendStartTag(currentRunRPrXml, name, attributes)
      else
        name match
          case "sst" =>
            totalCount = Option(attributes.getValue("count")).flatMap(_.toIntOption)

          case "si" =>
            resetEntry()
            inSi = true

          case "r" if inSi =>
            inRun = true
            currentRunText.clear()
            currentRunTextSeen = false
            currentRunRawRPr = None
            currentRunRPrXml.clear()

          case "rPr" if inRun =>
            runPropsDepth = 1
            currentRunRPrXml.clear()
            appendStartTag(currentRunRPrXml, name, attributes)

          case "t" if inRun =>
            inRunText = true
            textBuffer.clear()

          case "t" if inSi =>
            inPlainText = true
            textBuffer.clear()

          case _ => ()

    override def characters(ch: Array[Char], start: Int, length: Int): Unit =
      ruby.chars(ch, start, length)
      if runPropsDepth > 0 then
        currentRunRPrXml.append(Utility.escape(String.valueOf(ch, start, length)))

      if inPlainText || inRunText then textBuffer.appendAll(ch, start, length)

    override def endElement(uri: String, localName: String, qName: String): Unit =
      val name = elementName(localName, qName)

      if ruby.end(name) then ()
      else if runPropsDepth > 0 then
        appendEndTag(currentRunRPrXml, name)
        runPropsDepth -= 1
        if runPropsDepth == 0 then currentRunRawRPr = Some(currentRunRPrXml.toString)
      else
        name match
          case "t" if inRunText =>
            currentRunText.append(XmlUtil.decodeXstring(textBuffer.toString))
            currentRunTextSeen = true
            inRunText = false
            textBuffer.clear()

          case "t" if inPlainText =>
            plainTextBuffer.append(XmlUtil.decodeXstring(textBuffer.toString))
            plainTextSeen = true
            inPlainText = false
            textBuffer.clear()

          case "r" if inRun =>
            if !currentRunTextSeen then fail("Text run <r> missing <t> element")

            val (font, rawRPrXml) = finalizeRunProperties(currentRunRawRPr)
            currentRuns += TextRun(currentRunText.toString, font, rawRPrXml)
            inRun = false

          case "si" if inSi =>
            import com.tjclp.xl.cells.CellValue
            val value = buildEntry().fold(CellValue.Text.apply, CellValue.RichText.apply)
            ruby.annotate(value) match
              case CellValue.RichText(t) => emit(Right(t))
              case CellValue.Text(t) => emit(Left(t))
              case _ => fail("invalid shared-string value")
            inSi = false

          case _ => ()

    private def buildEntry(): SSTEntry =
      if currentRuns.nonEmpty && plainTextSeen then
        fail("SharedString <si> cannot mix plain <t> content with rich <r> runs")
      else if currentRuns.nonEmpty then Right(RichText(currentRuns.toVector))
      else if plainTextSeen then Left(plainTextBuffer.toString)
      else fail("SharedString <si> missing <t> element and has no <r> runs")

    private def resetEntry(): Unit =
      ruby.reset()
      inRun = false
      inPlainText = false
      inRunText = false
      runPropsDepth = 0

      textBuffer.clear()
      plainTextBuffer.clear()
      plainTextSeen = false

      currentRuns.clear()
      currentRunText.clear()
      currentRunTextSeen = false
      currentRunRPrXml.clear()
      currentRunRawRPr = None

    private def finalizeRunProperties(rawXml: Option[String]): (Option[Font], Option[String]) =
      rawXml match
        case None => (None, None)
        case Some(xml) =>
          XmlSecurity.parseSafe(xml, "xl/sharedStrings.xml <rPr>").toOption match
            case Some(elem) =>
              (Some(XmlUtil.parseRunProperties(elem)), Some(XmlUtil.compact(elem)))
            case None =>
              (None, Some(xml))

    private def appendStartTag(builder: StringBuilder, name: String, attributes: Attributes): Unit =
      builder.append('<').append(name)
      (0 until attributes.getLength).foreach { idx =>
        builder
          .append(' ')
          .append(attributeName(attributes, idx))
          .append("=\"")
          .append(Utility.escape(attributes.getValue(idx)))
          .append('"')
      }
      builder.append('>')

    private def appendEndTag(builder: StringBuilder, name: String): Unit =
      builder.append("</").append(name).append('>')

    private def attributeName(attributes: Attributes, idx: Int): String =
      val qName = attributes.getQName(idx)
      if qName != null && qName.nonEmpty then qName
      else attributes.getLocalName(idx)

    private def elementName(localName: String, qName: String): String =
      if localName != null && localName.nonEmpty then localName else qName

    private def fail(message: String): Nothing =
      throw new ParseFailure(message)
