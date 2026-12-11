package com.tjclp.xl.io.streaming

import java.nio.file.Path
import java.util.zip.{ZipEntry, ZipFile}

import org.xml.sax.{Attributes, InputSource, SAXException, SAXParseException}
import org.xml.sax.ext.DefaultHandler2
import org.xml.sax.helpers.DefaultHandler

import scala.util.Using
import scala.util.control.NonFatal
import scala.xml.parsing.NoBindingFactoryAdapter

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{CellValue, Comment}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.XlsbImport
import com.tjclp.xl.ooxml.{OoxmlComment, OoxmlComments, XlsxReader, XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

/**
 * Single-cell reads need at most one note. Scan the entire part for malformed records and repeated
 * refs (last wins), retaining only the selected note, one current subtree and a bounded positional
 * index of authors. Reuse both the OOXML comment codec and the model's author-prefix handling.
 */
private[io] object SaxCellComment:
  def read(
    zip: ZipFile,
    worksheetPath: String,
    target: ARef,
    config: ReaderConfig,
    spillDir: Option[Path]
  ): Either[Throwable, Option[Comment]] =
    try
      val part = Option(zip.getEntry(XlsbImport.relsPath(worksheetPath))).flatMap { entry =>
        val handler = new CommentRelationship
        // A malformed sheet relationship list has always meant no comment part.
        try
          parse(zip, entry, config, handler)
          handler.result.map { path =>
            if path.startsWith("/") then path.drop(1)
            else Path.of(worksheetPath).resolveSibling(path).normalize().toString.replace('\\', '/')
          }
        catch case _: SAXException => None
      }
      part.flatMap(p => Option(zip.getEntry(p))) match
        case None => Right(None)
        case Some(entry) =>
          Using.resource(new XlsxSharedStringIndex(spillDir)) { authors =>
            val handler = new Notes(target, authors, entry.getName)
            parse(zip, entry, config, handler)
            handler.result().left.map(error => new Exception(s"Failed to parse comments: $error"))
          }
    catch
      case limit: ZipEntryGuard.LimitExceeded => Left(new XLException(limit.error))
      case e: SAXParseException =>
        Left(
          new Exception(
            s"Failed to parse comments: XML parse error at line ${e.getLineNumber}, column ${e.getColumnNumber}: ${e.getMessage}",
            e
          )
        )
      case NonFatal(e) => Left(e)

  private def parse(
    zip: ZipFile,
    entry: ZipEntry,
    config: ReaderConfig,
    handler: DefaultHandler
  ): Unit =
    Using.resource(ZipEntryGuard.open(zip, entry, config)) { in =>
      val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
      handler match
        case lexical: DefaultHandler2 =>
          parser.setProperty("http://xml.org/sax/properties/lexical-handler", lexical)
        case _ => ()
      parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(in)), handler)
    }

  /** A worksheet can have a relationship per hyperlink. Retain only the first comment target. */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class CommentRelationship extends DefaultHandler:
    private var depth = 0
    private var valid = true
    private var found = Option.empty[String]
    override def startElement(uri: String, name: String, qn: String, attrs: Attributes): Unit =
      depth += 1
      if depth == 2 && name == "Relationship" then
        val kind = Option(attrs.getValue("Type"))
        val path = Option(attrs.getValue("Target"))
        if kind.isEmpty || path.isEmpty || Option(attrs.getValue("Id")).isEmpty then valid = false
        if found.isEmpty && kind.contains(XmlUtil.relTypeComments) then found = path

    override def endElement(uri: String, name: String, qn: String): Unit = depth -= 1
    def result: Option[String] = found.filter(_ => valid)

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Notes(target: ARef, authors: XlsxSharedStringIndex, path: String)
      extends DefaultHandler2:
    private var depth = 0
    private var section = ""
    private var inAuthor = false
    private val authorText = new StringBuilder
    private var count = 0
    private var note = Option.empty[OoxmlComment]
    private var current = Option.empty[NoBindingFactoryAdapter]
    private var failure = Option.empty[String]
    private var highest = Option.empty[(Int, ARef)]
    private var namespaces = List.empty[(String, String)]

    override def startPrefixMapping(prefix: String, uri: String): Unit =
      namespaces = (prefix -> uri) :: namespaces
      current.foreach(_.startPrefixMapping(prefix, uri))

    override def endPrefixMapping(prefix: String): Unit =
      val (before, after) = namespaces.span(_._1 != prefix)
      namespaces = before ::: after.drop(1)
      current.foreach(_.endPrefixMapping(prefix))

    override def startElement(uri: String, name: String, qn: String, attrs: Attributes): Unit =
      depth += 1
      if depth == 1 && name != "comments" then
        failure = Some(s"Expected <comments> but found <$name>")
      if depth == 2 then section = name
      if depth == 3 && section == "authors" && name == "author" then
        inAuthor = true
        authorText.clear()
      if depth == 3 && section == "commentList" && name == "comment" then
        val adapter = new NoBindingFactoryAdapter
        adapter.startDocument()
        namespaces.reverseIterator.foreach((prefix, ns) => adapter.startPrefixMapping(prefix, ns))
        current = Some(adapter)
      current.foreach(_.startElement(uri, name, qn, attrs))

    override def characters(ch: Array[Char], start: Int, length: Int): Unit =
      if inAuthor then authorText.appendAll(ch, start, length)
      current.foreach(_.characters(ch, start, length))

    override def startCDATA(): Unit = current.foreach(_.startCDATA())
    override def endCDATA(): Unit = current.foreach(_.endCDATA())
    override def comment(ch: Array[Char], start: Int, length: Int): Unit =
      current.foreach(_.comment(ch, start, length))
    override def processingInstruction(target: String, data: String): Unit =
      current.foreach(_.processingInstruction(target, data))

    override def endElement(uri: String, name: String, qn: String): Unit =
      current.foreach(_.endElement(uri, name, qn))
      if depth == 3 then
        if inAuthor then
          authors.append(Left(authorText.toString.trim))
          count += 1
          inAuthor = false
        current.foreach { adapter =>
          val node = adapter.rootElem
          OoxmlComments.fromXml(<comments><commentList>{node}</commentList></comments>) match
            case Left(error) => failure = failure.orElse(Some(error))
            case Right(result) => result.comments.foreach(visit)
        }
        current = None
      depth -= 1

    private def visit(c: OoxmlComment): Unit =
      if c.ref == target then note = Some(c)
      // The file can declare its authors after the comment list. Keep only the index needed to
      // validate all references at EOF. Any negative index is invalid regardless of author count.
      if highest.forall((id, _) => id >= 0 && (c.authorId < 0 || c.authorId > id)) then
        highest = Some((c.authorId, c.ref))

    def result(): Either[String, Option[Comment]] =
      authors.finish(None)
      val invalid = highest.collect {
        case (id, ref) if id < 0 || id >= count =>
          XLError
            .ParseError(path, s"Invalid authorId $id for comment ${ref.toA1} (authors: $count)")
            .message
      }
      failure.orElse(invalid) match
        case Some(error) => Left(error)
        case None =>
          note match
            case None => Right(None)
            case Some(c) =>
              authors(c.authorId) match
                case CellValue.Text(author) =>
                  val one = OoxmlComments(Vector(author), Vector(c.copy(authorId = 0)))
                  XlsxReader
                    .convertToDomainComments(one, path)
                    .left
                    .map(_.message)
                    .map(_.get(target))
                case _ => Left(s"Missing comment author ${c.authorId}")
