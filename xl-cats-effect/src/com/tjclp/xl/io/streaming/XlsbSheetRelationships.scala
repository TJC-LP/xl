package com.tjclp.xl.io.streaming

import java.io.{InputStream, OutputStream, RandomAccessFile}
import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import org.xml.sax.{Attributes, InputSource, SAXException}
import org.xml.sax.helpers.DefaultHandler

import scala.util.Using
import scala.util.control.NonFatal

import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.XlsbImport
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlSecurity}

/**
 * A worksheet can have a hyperlink relationship for every row. Keep only the links needed by the
 * caller, but validate required attributes and unique IDs for the whole part. Resolution (including
 * the refusal of external targets) stays in XlsbImport.Package.target.
 */
private[io] object XlsbSheetRelationships:
  def select(
    pkg: XlsbImport.Package,
    path: String,
    kind: String,
    spillDir: Option[Path],
    firstOnly: Boolean = false
  ): XLResult[Relationships] =
    try
      pkg.openPart(path).flatMap { raw =>
        Using.resources(raw, new Seen(spillDir)) { (in, seen) =>
          val counted = new Counted(in)
          val handler = new Selector(kind, firstOnly, seen)
          // As in Package.xmlBytes, use the strict XML parser on the original XML bytes.
          val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
          val result =
            try
              parser.parse(InputSource(counted), handler)
              handler.result(path)
            catch
              case e: SAXException => Left(XLError.ParseError(path, e.toString))
          // A malformed prefix cannot hide an inflation limit or a truncated entry in its tail.
          counted.transferTo(OutputStream.nullOutputStream())
          if pkg.entry(path).exists(_.getSize == counted.count) then result
          else Left(XLError.ParseError(path, "ZIP size mismatch"))
        }
      }
    catch
      case e: ZipEntryGuard.LimitExceeded => Left(e.error)
      case e: XLException => Left(e.error)
      case NonFatal(e) => Left(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))

  /** Shield the input from a SAX close. The enclosing Using owns the guarded entry. */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Counted(in: InputStream) extends InputStream:
    private var total = 0L
    def count: Long = total

    override def read(): Int =
      val b = in.read()
      if b >= 0 then total += 1
      b

    override def read(bytes: Array[Byte], start: Int, length: Int): Int =
      val n = in.read(bytes, start, length)
      if n > 0 then total += n
      n

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Selector(kind: String, firstOnly: Boolean, seen: Seen) extends DefaultHandler:
    private var depth = 0
    private var missing = Option.empty[String]
    private var duplicate = false
    private var found = false
    private val matches = Vector.newBuilder[Relationship]

    override def startElement(uri: String, name: String, qn: String, attrs: Attributes): Unit =
      depth += 1
      if depth == 2 && name == "Relationship" && missing.isEmpty then
        def required(key: String): Option[String] =
          val value = Option(attrs.getValue(key))
          if value.isEmpty then missing = Some(key)
          value
        for
          id <- required("Id")
          relType <- required("Type")
          target <- required("Target")
        do
          if !duplicate && !seen.add(id) then duplicate = true
          if relType == kind && (!found || !firstOnly) then
            matches += Relationship(id, relType, target, Option(attrs.getValue("TargetMode")))
            found = true

    override def endElement(uri: String, name: String, qn: String): Unit = depth -= 1

    def result(path: String): XLResult[Relationships] =
      missing match
        case Some(key) =>
          Left(
            XLError.ParseError(
              path,
              s"Relationships parse errors: Missing required attribute: $key"
            )
          )
        case None if duplicate => Left(XLError.ParseError(path, "duplicate relationship ID"))
        case None => Right(Relationships(matches.result()))

  /** Compare complete XML strings, including non-ASCII and case distinctions, after spilling. */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Seen(dir: Option[Path])
      extends SpillableStrings[String](128 * 1024),
        AutoCloseable:
    private var spill = Option.empty[ScratchFile]

    def add(id: String): Boolean =
      val next = uniqueCount
      intern(id) == next

    override protected def length(id: String): Long = id.length * 2L
    override protected def encode(id: String): Array[Byte] = id.getBytes(UTF_8)
    override protected def decode(bytes: Array[Byte]): String = new String(bytes, UTF_8)

    override protected def open(): RandomAccessFile =
      val scratch = new ScratchFile(() =>
        dir.fold(Files.createTempFile("xl-rels-", ".bin"))(d =>
          Files.createTempFile(d, "xl-rels-", ".bin")
        )
      )
      spill = Some(scratch)
      scratch.file

    def close(): Unit = spill.foreach(_.close())
