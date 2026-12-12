package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.workbooks.Workbook

/**
 * SpreadsheetML rPr and BrtFont share the font fields, with rFont in place of name. Rich runs
 * reference their full native record. Fonts with distinct scripts, charsets or decorations may have
 * the same simplified Font projection.
 */
private[xl] object XlsbRunFonts:
  import XlsbStyleRecords.u16

  final case class Prepared(
    values: Vector[(String, Vector[Byte])],
    losses: Vector[(String, String)]
  ):
    def strict: XLResult[Prepared] = losses.headOption match
      case Some((at, why)) => Left(XLError.UnsupportedCapability("encode XLSB rich text", at, why))
      case None => Right(this)

  final case class Bound(bytes: Array[Byte], ids: Map[String, Int], fontCount: Int)

  def of(
    wb: Workbook,
    storedNotes: Map[Int, com.tjclp.xl.ooxml.OoxmlComments] = Map.empty,
    auditEmptyRuns: Boolean = false
  ): XLResult[Prepared] =
    val omitted = Vector.newBuilder[(String, String)]
    def sources(at: String, text: com.tjclp.xl.richtext.RichText): Iterator[(String, String)] =
      if auditEmptyRuns && text.runs.exists(r =>
          r.text.isEmpty && (r.font.nonEmpty || r.rawRPrXml.nonEmpty)
        )
      then
        omitted += at -> "zero-width rich-text formatting cannot be encoded as a BIFF12 character run"
      text.fontSources.flatMap(_._2).map(s => at -> s)
    val properties = wb.sheets.iterator.zipWithIndex.flatMap { (sheet, index) =>
      val cells = sheet.cells.iterator.flatMap { c =>
        c.value match
          case CellValue.RichText(rt) => sources(s"${sheet.name.value}!${c.toA1}", rt)
          case _ => Iterator.empty
      }
      val noteText = storedNotes.get(index) match
        case Some(stored) => stored.comments.map(c => c.ref -> c.text)
        case None => sheet.comments.toVector.map((ref, c) => ref -> c.text)
      val notes =
        noteText.sortBy((r, _) => (r.row.index0, r.col.index0)).iterator.flatMap { (r, text) =>
          sources(s"${sheet.name.value}!${r.toA1} note", text)
        }
      cells ++ notes
    }
    prepare(properties).map { prepared =>
      val emptyRuns = omitted.result()
      if emptyRuns.isEmpty then prepared
      else prepared.copy(losses = (prepared.losses ++ emptyRuns).distinct)
    }

  def prepare(items: Iterator[(String, String)]): XLResult[Prepared] =
    val unique = mutable.LinkedHashMap.empty[String, String]
    items.foreach((at, xml) => unique.getOrElseUpdate(xml, at))
    unique.toVector
      .traverse { (xml, at) =>
        encode(xml, at).map { (bytes, losses) => ((xml, bytes), losses.map(at -> _)) }
      }
      .map(v => Prepared(v.map(_._1), v.flatMap(_._2)))

  private def encode(xml: String, at: String): XLResult[(Vector[Byte], Vector[String])] =
    XmlSecurity.parseSafe(xml, at).flatMap { root =>
      def recognized(n: Elem): Boolean = Option(n.namespace).forall(ns =>
        ns.isEmpty || ns == XmlUtil.nsSpreadsheetML || ns == "http://purl.oclc.org/ooxml/spreadsheetml/main"
      )
      if root.label != "rPr" || !recognized(root) then
        Left(XLError.ParseError(at, "expected SpreadsheetML rPr"))
      else
        val children = root.child.collect { case c: Elem => c }.toVector
        val (regular, foreign) = children.partition(recognized)
        val font = root.copy(
          label = "font",
          child = regular.map(c => if c.label == "rFont" then c.copy(label = "name") else c)
        )
        val duplicates = regular
          .groupBy(c => if c.label == "rFont" then "name" else c.label)
          .toVector
          .collect { case (name, values) if values.size > 1 => s"repeated run property $name" }
          .sorted
        XlsbStyleBinary.encode(at, XlsbStyleXml.fonts, font).map { (bytes, losses) =>
          bytes.toVector -> (losses.map(
            _.replace("fonts: font/", "run property ")
          ) ++ duplicates ++ foreign.map(n => s"foreign run property {${n.namespace}}${n.label}"))
        }
    }

  /**
   * The Font domain holds the common display fields. Retain additional native run fields in the
   * existing TextRun rPr slot, so XML conversion and later native authoring can recover them.
   */
  def properties(r: Biff12.Record): XLResult[Option[String]] =
    for
      flags <- r.byte(2); script <- r.u16(6); family <- r.byte(9); charset <- r.byte(10)
      color <- r.byte(12); tint <- r.u16(14); scheme <- r.byte(20)
      result <-
        if (flags & 0xf8) == 0 && script == 0 && family == 0 && charset == 0 && scheme == 0 && (color >>> 1) != 1 && !(tint != 0 && (color >>> 1) == 2)
        then Right(None)
        else
          XlsbStyleXml.row(XlsbStyleXml.fonts, r).map { font =>
            val kids = font.child.map {
              case e: Elem if e.label == "name" => e.copy(label = "rFont"); case other => other
            }
            Some(XmlUtil.compact(font.copy(label = "rPr", child = kids)))
          }
    yield result

  private def fontKey(bytes: Vector[Byte]): Vector[Byte] =
    // Compare the meaningful font fields. An indexed/automatic/theme color can carry a
    // cached RGB value, and FontFlags has three ignored fields (§§2.4.337 and 2.5.53).
    if bytes.size < 20 then bytes
    else
      val b = bytes.toArray
      b(2) = (b(2) & 0xfa).toByte; b(3) = 0
      val color = (b(12) & 255) >>> 1
      b(12) = ((color << 1) | (if color == 2 then 1 else 0)).toByte
      if color == 0 || color == 2 then b(13) = 0
      if color != 2 then java.util.Arrays.fill(b, 16, 20, 0.toByte)
      b.toVector

  def resolve(xml: String, fonts: Map[com.tjclp.xl.styles.font.Font, Int]): XLResult[Int] =
    for
      prepared <- prepare(Iterator.single("rich text" -> xml)).flatMap(_.strict)
      bytes <- prepared.values.headOption
        .map(x => fontKey(x._2))
        .toRight(XLError.StyleError("missing rich text font definition"))
      id <- fonts.iterator
        .collectFirst {
          case (f, i) if XlsbStyleWriter.fontRecord(f).exists(b => fontKey(b.toVector) == bytes) =>
            i
        }
        .toRight(XLError.StyleError("rich text font requires a new indexed BrtFont"))
    yield id

  /**
   * A row stream discovers fonts as it goes. Allocate native records in that same order so already
   * staged string frames remain valid when the workbook's styles part is assembled.
   */
  final class StreamRegistry(base: Vector[com.tjclp.xl.styles.font.Font]):
    import com.tjclp.xl.styles.font.Font
    import com.tjclp.xl.richtext.TextRun
    private val native = mutable.HashMap.empty[Vector[Byte], Int]
    private val extra = mutable.ArrayBuffer.empty[Vector[Byte]]
    private val baseIds = base.zipWithIndex.reverseIterator.toMap
    private var typed = baseIds
    private var raw = Map.empty[String, Int]
    private var rawChars = 0L
    private lazy val initialized = base.zipWithIndex.traverse_ { (font, id) =>
      XlsbStyleWriter.fontRecord(font).map { bytes =>
        native.getOrElseUpdate(fontKey(bytes.toVector), id); ()
      }
    }
    def fontIds = typed
    def rawIds = raw
    def count = base.size + extra.size
    def appended = extra.toVector
    private def intern(bytes: Vector[Byte]): XLResult[Int] =
      val key = fontKey(bytes)
      native.get(key) match
        case Some(id) => Right(id)
        case None if count >= 65491 =>
          Left(XLError.StyleError("too many XLSB fonts for streaming rich text"))
        case None =>
          val id = count; extra += bytes; native.update(key, id); Right(id)
    def register(rich: com.tjclp.xl.richtext.RichText): XLResult[Unit] =
      // Equivalent BrtFonts can have arbitrarily many source spellings. Only native IDs
      // must survive between cells. Keep common aliases hot, but never clear mid-string.
      if typed.size - baseIds.size + raw.size >= 1024 || rawChars >= 256 * 1024 then
        typed = baseIds
        raw = Map.empty
        rawChars = 0L
      initialized.flatMap(_ =>
        rich.fontSources.toVector.traverse_ { (font, props) =>
          props match
            case Some(xml) if !raw.contains(xml) =>
              encode(xml, "streamed rich text").flatMap { (bytes, loss) =>
                loss.headOption match
                  case Some(why) =>
                    Left(
                      XLError.UnsupportedCapability("encode XLSB rich text", "streamed cell", why)
                    )
                  case None =>
                    intern(bytes).map { id =>
                      raw = raw.updated(xml, id)
                      rawChars += xml.length
                    }
              }
            case Some(_) => Right(())
            case None =>
              font.filterNot(typed.contains).traverse_ { font =>
                XlsbStyleWriter
                  .fontRecord(font)
                  .flatMap(b => intern(b.toVector))
                  .map(id => typed = typed.updated(font, id))
              }
        }
      )

  /** Append only missing font records, preserving pre-existing XF and rich run font indices. */
  def bind(
    path: String,
    source: Array[Byte],
    prepared: Prepared,
    knownCount: Int
  ): XLResult[Bound] =
    if prepared.values.isEmpty then Right(Bound(source, Map.empty, knownCount))
    else
      import XlsbStyleXml.fonts
      import XlsbWorksheetSpans.{Patch, frame, le, render}
      for
        all <- XlsbStyleXml.records(path, source)
        start <- all.begins.get(fonts).toRight(XLError.StyleError("missing XLSB font collection"))
        end <- all.ends.get(fonts).toRight(XLError.StyleError("unclosed XLSB font collection"))
        rows = all.rows.getOrElse(fonts, Vector.empty)
        _ <- Either.cond(
          rows.size == knownCount,
          (),
          XLError.StyleError("inconsistent XLSB run font table size")
        )
        ids = mutable.LinkedHashMap.from(
          rows.zipWithIndex.map((r, i) => fontKey(r.payloadBytes.toVector) -> i)
        )
        additions = mutable.ArrayBuffer.empty[Vector[Byte]]
        mappings = prepared.values.map { (xml, bytes) =>
          val id = ids.getOrElseUpdate(
            fontKey(bytes),
            { val slot = rows.size + additions.size; additions += bytes; slot }
          )
          xml -> id
        }.toMap
        extra = additions.toVector
        count = rows.size + extra.size
        _ <- Either.cond(
          count <= 65491,
          (),
          XLError.StyleError("too many XLSB fonts for rich text")
        )
        bytes <-
          if extra.isEmpty then Right(source)
          else
            val hdr = start.payloadBytes
            if hdr.length < 4 then Left(start.invalid("truncated font count"))
            else
              le(hdr).putInt(0, count)
              val append = Biff12Out.encode(out => extra.foreach(f => out.record(43, f.toArray)))
              render(
                path,
                source,
                Vector(frame(start, hdr), Patch(end.frameOffset, end.frameOffset, append))
              )
      yield Bound(bytes, mappings, count)
