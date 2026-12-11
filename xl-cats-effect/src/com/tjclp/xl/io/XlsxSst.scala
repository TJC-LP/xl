package com.tjclp.xl.io

import java.io.{BufferedWriter, OutputStream, OutputStreamWriter, RandomAccessFile}
import java.nio.ByteBuffer
import java.nio.charset.StandardCharsets
import java.nio.file.Path
import java.util.zip.{CRC32, ZipEntry, ZipOutputStream}

import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.streaming.{ScratchFile, SpillableStrings}
import com.tjclp.xl.ooxml.{Compression, WriterConfig, XmlUtil}

/**
 * Workbook-scoped, single-writer shared-string table. Keep small dictionaries in memory so repeated
 * labels and numeric-only workbooks cost no extra file. Either many short IDs or a few long labels
 * can trigger a spill. Migrate in insertion order so indices already emitted in worksheets remain
 * valid. Both paths serialize in this same order.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var"))
private[io] final class XlsxSst(createSpill: () => Path) extends StringInterner, AutoCloseable:
  private var references = 0L
  private var spill = Option.empty[ScratchFile]
  private val strings = new SpillableStrings[String](512 * 1024):
    override protected def open(): RandomAccessFile =
      val scratch = new ScratchFile(createSpill)
      spill = Some(scratch)
      scratch.file

    // Preserve every UTF-16 code unit, including lone surrogates that ST_Xstring encodes.
    // A charset encoder would replace these and potentially merge distinct entries.
    override protected def length(s: String): Long = s.length * 2L
    override protected def encode(s: String): Array[Byte] =
      val bytes = ByteBuffer.allocate(s.length * 2)
      bytes.asCharBuffer().put(s)
      bytes.array()
    override protected def decode(bytes: Array[Byte]): String =
      ByteBuffer.wrap(bytes).asCharBuffer().toString

  def indexFor(s: String): Int =
    if references == 0xffffffffL then
      throw XLException(XLError.InvalidWorkbook("too many XLSX shared-string references"))
    references += 1
    strings.intern(s)

  def close(): Unit = spill.foreach(_.close())

  def writePart(zip: ZipOutputStream, config: WriterConfig): Unit =
    val entry = new ZipEntry("xl/sharedStrings.xml")
    entry.setTime(0L)
    entry.setMethod(config.compression.zipMethod)
    if config.compression == Compression.Stored then
      // STORED requires size and CRC before putNextEntry. Replay from the dictionary without
      // materializing a DOM or retaining a second copy of the whole serialized part.
      val info = new EntryInfo
      render(info, config.prettyPrint)
      entry.setSize(info.length)
      entry.setCompressedSize(info.length)
      entry.setCrc(info.crc.getValue)
    zip.putNextEntry(entry)
    render(zip, config.prettyPrint)
    zip.closeEntry()

  private final class EntryInfo extends OutputStream:
    val crc = new CRC32
    var length = 0L
    override def write(b: Int): Unit =
      crc.update(b)
      length += 1
    override def write(bytes: Array[Byte], offset: Int, size: Int): Unit =
      crc.update(bytes, offset, size)
      length += size

  private def render(target: OutputStream, pretty: Boolean): Unit =
    val unique = strings.uniqueCount
    val out = new BufferedWriter(new OutputStreamWriter(target, StandardCharsets.UTF_8), 65536)
    out.write("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""")
    // Match the compact serializer and scala.xml.PrettyPrinter's two-space indentation,
    // including the split before the long namespace declaration. Never wrap a <t> text
    // node, which would change the actual cell value for a long label.
    out.write(if pretty then "\n<sst \n" else "\n<sst ")
    out.write(
      s"""xmlns="${XmlUtil.nsSpreadsheetML}" uniqueCount="$unique" count="$references""""
    )
    if unique == 0 && !pretty then out.write("/>")
    else
      out.write(">")
      val buffer = new StringBuilder
      strings.foreach { text =>
        val escaped = XmlUtil.escapeXstring(text)
        buffer.clear()
        buffer.append(if pretty then "\n  <si>\n    " else "<si>")
        if XmlUtil.needsXmlSpacePreserve(escaped) then buffer.append("""<t xml:space="preserve">""")
        else buffer.append("<t>")
        if pretty then buffer.append(scala.xml.Utility.escape(escaped)).append("</t>\n  </si>")
        else XmlUtil.escapeText(escaped, buffer).append("</t></si>")
        out.write(buffer.toString)
      }
      out.write(if pretty then "\n</sst>\n" else "</sst>")
    out.flush()
