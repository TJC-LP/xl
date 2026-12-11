package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, RandomAccessFile}
import java.nio.ByteBuffer
import java.nio.file.{Files, Path}

import scala.util.Using
import scala.util.boundary
import scala.util.boundary.break
import scala.util.control.NonFatal

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{CellValue, Comment}
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.XlsbImport
import com.tjclp.xl.ooxml.{OoxmlComment, OoxmlComments, XlsxReader}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.ooxml.xlsb.XlsbSheetObjects
import com.tjclp.xl.richtext.RichText

/**
 * Validate the complete BIFF12 note part while selecting just one note. Repeated authors retain
 * their physical indices. The author list and duplicate-cell check both spill independently. A
 * note's revision UID is package metadata and is absent from the domain Comment.
 */
private[io] object XlsbCommentReader:
  def select(
    pkg: XlsbImport.Package,
    path: String,
    target: ARef,
    styles: WorkbookStyles,
    spillDir: Option[Path]
  ): XLResult[Option[Comment]] =
    try
      pkg.openPart(path).flatMap { raw =>
        Using.resources(raw, new XlsxSharedStringIndex(spillDir), new Seen(spillDir)) {
          (in, authors, seen) =>
            val records =
              new XlsbRecordInput(path, new BufferedInputStream(in), pkg.config, beginKind = 628)
            scan(path, records, target, styles, pkg.stringLimit, authors, seen).flatMap { result =>
              Either.cond(
                pkg.entry(path).exists(_.getSize == records.position),
                result,
                XLError.ParseError(path, "ZIP size mismatch")
              )
            }
        }
      }
    catch
      case e: ZipEntryGuard.LimitExceeded => Left(e.error)
      case e: XLException => Left(e.error)
      case NonFatal(e) => Left(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))

  // RichStr contains at most two 32,767-code-unit strings, 32,767 four-byte formatting runs
  // and 32,767 ten-byte phonetic runs. Bound even the payload of a record padded with junk.
  private val maxText =
    1 + 4 * 4 + 32767 * (2 + 2 + 4 + 10) + 1 // extra byte detects an invalid trailing array

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def scan(
    path: String,
    in: XlsbRecordInput,
    target: ARef,
    styles: WorkbookStyles,
    limit: Int,
    authors: XlsxSharedStringIndex,
    seen: Seen
  ): XLResult[Option[Comment]] = boundary:
    def checked[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    var authorCount = 0
    var pending = Option.empty[(ARef, Int)]
    var text = Option.empty[RichText]
    var selected = Option.empty[OoxmlComment]
    var done = false
    while !done do
      checked(in.next()) match
        case None => break(Left(in.invalid(in.position, "missing end record 629")))
        case Some(h) =>
          h.kind match
            case 632 =>
              val r = checked(in.readTransient(h, 4 + 2 * 54))
              val n = checked(r.int(0))
              if n > 54 && n <= (h.size - 4) / 2 then
                break(Left(XLError.SecurityError(s"${r.location} string length $n exceeds 54")))
              val author = checked(r.string(0, 54))
              authors.append(Left(if author.trim.isEmpty then "" else author))
              authorCount += 1
            case 635 =>
              val r = checked(in.readTransient(h, 36))
              if pending.nonEmpty then break(Left(r.invalid("unfinished comment")))
              val header = checked(XlsbSheetObjects.commentHeader(r, authorCount))
              if !seen.add(header._1) then
                break(Left(r.invalid("invalid or duplicate comment cell")))
              checked(r.byte(35)) // Legacy sharing GUID is part of the fixed header.
              pending = Some(header)
            case 637 =>
              val r = checked(in.readTransient(h, maxText))
              if pending.isEmpty || text.isDefined then
                break(Left(r.invalid("unexpected comment text")))
              text = Some(
                checked(
                  XlsbSheetObjects.commentText(r, styles.fonts, limit, styles.richRunProperties)
                )
              )
            case 636 =>
              val r = checked(in.readTransient(h, 0))
              val (ref, author) = pending.getOrElse(break(Left(r.invalid("missing comment start"))))
              if ref == target then
                selected = Some(OoxmlComment(ref, author, text.getOrElse(RichText.plain(""))))
              pending = None
              text = None
            case 629 =>
              val r = checked(in.readTransient(h, 0))
              if !in.atEnd then break(Left(in.invalid(h.offset, "data after end record")))
              if pending.nonEmpty then break(Left(r.invalid("unfinished comment")))
              done = true
            case _ => checked(in.discard(h))
    selected match
      case None => Right(None)
      case Some(c) =>
        authors.finish(None)
        authors(c.authorId) match
          case CellValue.Text(name) =>
            val one = OoxmlComments(Vector(name), Vector(c.copy(authorId = 0)))
            XlsxReader.convertToDomainComments(one, path).map(_.get(target))
          case _ => Left(XLError.ParseError(path, s"missing comment author ${c.authorId}"))

  /** A repeated reference anywhere in this part is invalid, even after the requested cell. */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Seen(dir: Option[Path]) extends SpillableStrings[ARef](32768), AutoCloseable:
    private var spill = Option.empty[ScratchFile]

    def add(ref: ARef): Boolean =
      val next = uniqueCount
      intern(ref) == next

    override protected def length(ref: ARef): Long = 8L
    override protected def encode(ref: ARef): Array[Byte] =
      ByteBuffer.allocate(8).putInt(ref.col.index0).putInt(ref.row.index0).array()
    override protected def decode(bytes: Array[Byte]): ARef =
      val b = ByteBuffer.wrap(bytes)
      ARef.from0(b.getInt(0), b.getInt(4))

    override protected def open(): RandomAccessFile =
      val scratch = new ScratchFile(() =>
        dir.fold(Files.createTempFile("xl-notes-", ".bin"))(d =>
          Files.createTempFile(d, "xl-notes-", ".bin")
        )
      )
      spill = Some(scratch)
      scratch.file

    def close(): Unit = spill.foreach(_.close())
