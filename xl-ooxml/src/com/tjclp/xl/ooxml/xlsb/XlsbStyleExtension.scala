package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays

import scala.collection.immutable.ArraySeq

import cats.syntax.all.*

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.style.{OoxmlStyles, WorkbookStyles}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.border.Border
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * Append-only changes to source styles.bin. Existing component IDs remain valid across all parts.
 */
private[xlsb] object XlsbStyleExtension:
  import XlsbStyleRecords.*
  import XlsbStyleWriter.*

  private type Bytes = ArraySeq[Byte]
  private def immutable(a: Array[Byte]): Bytes = ArraySeq.unsafeWrapArray(a)
  private def error(reason: String): XLError = XLError.StyleError(reason)
  private val ordered = Vector(Formats, Fonts, Fills, Borders, StyleXfs, CellXfs)

  /**
   * Original records are spans in the source; additions are indexed by their complete encoding. Two
   * fonts with equal Font projections may differ in charset, scheme or strikeout.
   */
  private final case class Table(
    original: Vector[Biff12.Record],
    ids: Map[Bytes, Int],
    added: Vector[Bytes]
  ):
    def size: Int = original.size + added.size
    def intern(bytes: Array[Byte]): (Table, Int) =
      val key = immutable(bytes)
      ids.get(key) match
        case Some(n) => this -> n
        case None => copy(ids = ids.updated(key, size), added = added :+ key) -> size

  private final case class Tables(
    rows: Map[Int, Table],
    codeIds: Map[NumFmt, Int],
    usedFormatIds: Set[Int],
    originalFormats: Map[Int, NumFmt]
  ):
    def intern(section: Int, payload: Array[Byte]): (Tables, Int) =
      val (t, id) = rows(section).intern(payload)
      copy(rows = rows.updated(section, t)) -> id
    def format(style: CellStyle): XLResult[(Tables, Int)] = style.numFmt match
      case custom: NumFmt.Custom =>
        NumFmt
          .existingId(style.numFmtId, custom, originalFormats)
          .orElse(codeIds.get(custom)) match
          case Some(id) => Right(this -> id)
          case None =>
            for
              id <- (164 to 382)
                .find(i => !usedFormatIds(i))
                .toRight(error("XLSB custom format table is full"))
              payload <- formatRecord(id, custom)
              updated = intern(Formats, payload)._1
            yield updated.copy(
              codeIds = codeIds.updated(custom, id),
              usedFormatIds = usedFormatIds + id
            ) -> id
      case fmt =>
        val requested = style.numFmtId
          .filter(i => i >= 0 && i < NumFmt.FirstCustomId)
          .orElse(NumFmt.builtInId(fmt))
        requested match
          case Some(id) if originalFormats.get(id).exists(_ != fmt) =>
            format(style.withNumFmt(NumFmt.Custom(NumFmt.formatCode(fmt))))
          case Some(id) => Right(this -> id)
          case None => Left(error("missing number format"))

  private final case class Layout(
    sections: Map[Int, Vector[Biff12.Record]],
    starts: Map[Int, Biff12.Record],
    ends: Map[Int, Biff12.Record],
    active: Option[Int]
  ):
    def observe(r: Biff12.Record): Layout =
      if ordered.contains(r.kind) then
        copy(starts = starts.updated(r.kind, r), active = Some(r.kind))
      else
        active match
          case Some(s) if r.kind == s + 1 => copy(ends = ends.updated(s, r), active = None)
          case Some(s) if sectionItem.get(s).contains(r.kind) =>
            copy(sections = sections.updated(s, sections.getOrElse(s, Vector.empty) :+ r))
          case _ => this

  def apply(
    path: String,
    source: Array[Byte],
    edits: Vector[(Option[Int], CellStyle)],
    runFonts: Vector[Font]
  ): XLResult[XlsbStyles.Extended] =
    for
      model <- XlsbStyles.read(path, source)
      layout <- Biff12.fold(path, source, 278, 279, Layout(Map.empty, Map.empty, Map.empty, None))(
        (l, r) => Right(l.observe(r))
      )
      initial <- start(layout, model)
      afterStyles <- edits.foldM(initial -> Vector.empty[Int]) {
        case ((tables, ids), (base, style)) =>
          addStyle(tables, layout, model, base, style).map((next, id) => next -> (ids :+ id))
      }
      (styles, assigned) = afterStyles
      afterFonts <- runFonts.foldM(styles -> Map.empty[Font, Int]) { case ((tables, ids), font) =>
        fontRecord(font).map { b =>
          val (next, id) = tables.intern(Fonts, b)
          next -> ids.updated(font, id)
        }
      }
      (all, fontIds) = afterFonts
      _ <- Either.cond(
        all.rows(Fonts).size <= 65491 && all.rows(Fills).size <= 65431 && all
          .rows(Borders)
          .size <= 65430 && all.rows(CellXfs).size <= 65430,
        (),
        error("XLSB style component limit exceeded")
      )
      bytes <- rewrite(source, layout, all)
    yield XlsbStyles.Extended(bytes, assigned, fontIds, all.rows(Fonts).size)

  private def start(l: Layout, model: WorkbookStyles): XLResult[Tables] =
    val existing = ordered.map { section =>
      val rs = l.sections.getOrElse(section, Vector.empty)
      val byPayload = rs.iterator.zipWithIndex.map((r, i) => immutable(r.payloadBytes) -> i).toMap
      section -> Table(rs, byPayload, Vector.empty)
    }.toMap
    val tables = Tables(
      existing,
      model.customNumFmts.iterator.filter(_._1 >= NumFmt.FirstCustomId).map(_.swap).toMap,
      model.customNumFmts.map(_._1).toSet,
      model.customNumFmts.toMap
    )
    // When an optional table is absent its implicit slot zero must precede any newly added entry.
    for
      fonts <-
        if l.starts.contains(Fonts) then Right(tables)
        else fontRecord(Font.default).map(tables.intern(Fonts, _)._1)
      fills <-
        if l.starts.contains(Fills) then Right(fonts)
        else
          Vector(Fill.None, OoxmlStyles.defaultGray125).foldM(fonts)((t, f) =>
            fillRecord(f).map(t.intern(Fills, _)._1)
          )
      all <-
        if l.starts.contains(Borders) then Right(fills)
        else borderRecord(Border.none).map(fills.intern(Borders, _)._1)
    yield all

  private def u16(a: Array[Byte], n: Int) = (a(n) & 255) | ((a(n + 1) & 255) << 8)
  private def put16(a: Array[Byte], n: Int, value: Int): Unit =
    a(n) = value.toByte
    a(n + 1) = (value >>> 8).toByte

  private def addStyle(
    t: Tables,
    l: Layout,
    model: WorkbookStyles,
    id: Option[Int],
    style: CellStyle
  ): XLResult[(Tables, Int)] =
    id.traverse { i =>
      for
        base <- model.styleAt(i).toRight(error(s"unknown source cell XF $i"))
        r <- t.rows(CellXfs).original.lift(i).toRight(error(s"missing source cell XF $i"))
      yield (i, base, r)
    }.flatMap {
      case Some((i, base, _)) if base == style => Right(t -> i)
      case origin =>
        val old = origin.map(_._2)
        val raw = origin.map(_._3.payloadBytes)
        def oldId(offset: Int) = raw.map(u16(_, offset))
        def add(section: Int, changed: Boolean, offset: Int, tables: Tables)(
          make: => XLResult[Array[Byte]]
        ) =
          oldId(offset)
            .filter(_ => !changed)
            .fold(make.map(tables.intern(section, _)))(v => Right(tables -> v))
        val fontChanged = old.forall(_.font != style.font)
        val fillChanged = old.forall(_.fill != style.fill)
        val borderChanged = old.forall(_.border != style.border)
        val fmtChanged = old.forall(o =>
          o.numFmt != style.numFmt || style.numFmtId.exists(id => !o.numFmtId.contains(id))
        )
        val alignChanged = old.forall(_.align != style.align)
        for
          f <-
            if old.isEmpty && style.font == Font.default then Right(t -> 0)
            else
              add(Fonts, fontChanged, 4, t) {
                fontRecord(style.font).map { fresh =>
                  (for
                    previous <- old
                    i <- oldId(4)
                    part <- t.rows(Fonts).original.lift(i)
                  yield mergeFont(part.payloadBytes, previous.font, style.font, fresh))
                    .getOrElse(fresh)
                }
              }
          (withFont, font) = f
          g <- add(Fills, fillChanged, 6, withFont)(fillRecord(style.fill))
          (withFill, fill) = g
          b <- add(Borders, borderChanged, 8, withFill) {
            borderRecord(style.border).map { fresh =>
              (for
                previous <- old
                i <- oldId(8)
                part <- t.rows(Borders).original.lift(i)
              yield mergeBorder(part.payloadBytes, previous.border, style.border, fresh))
                .getOrElse(fresh)
            }
          }
          (withBorder, border) = b
          n <- oldId(2)
            .filter(_ => !fmtChanged)
            .fold(withBorder.format(style))(i => Right(withBorder -> i))
          (tables, format) = n
          encoded <- xfRecord(
            style.copy(numFmtId = Some(format)),
            Components(
              Map(style.font -> font),
              Map(style.fill -> fill),
              Map(style.border -> border),
              Map(style.numFmt -> format),
              Set(format)
            )
          )
          _ <- origin.traverse_ { (i, _, r) =>
            val follower = t
              .rows(CellXfs)
              .original
              .lift(i + 1)
              .map(_.frameOffset)
              .orElse(l.ends.get(CellXfs).map(_.frameOffset))
            Either.cond(
              follower.contains(r.endOffset),
              (),
              error(s"cannot clone XF $i with attached binary extensions")
            )
          }
        yield
          val result = raw.fold(encoded) { original =>
            val changes = Vector(
              (fmtChanged, 1, 2),
              (fontChanged, 2, 4),
              (borderChanged, 8, 8),
              (fillChanged, 16, 6)
            )
            var flags = u16(original, 14)
            changes.foreach { (changed, flag, at) =>
              if changed then
                flags |= flag
                put16(original, at, u16(encoded, at))
            }
            if alignChanged then
              flags |= 4
              original(10) = encoded(10)
              original(11) = encoded(11)
              original(12) = ((original(12) & 0x80) | (encoded(12) & 127)).toByte
            if old.exists(_.protection != style.protection) then
              flags = if style.protection.nonEmpty then flags | 32 else flags & ~32
              original(13) = ((original(13) & ~48) | (encoded(13) & 48)).toByte
            put16(original, 14, flags)
            original
          }
          tables.intern(CellXfs, result)
    }

  private def mergeFont(
    original: Array[Byte],
    old: Font,
    font: Font,
    encoded: Array[Byte]
  ): Array[Byte] =
    if old.sizePt != font.sizePt then put16(original, 0, u16(encoded, 0))
    if old.bold != font.bold then
      put16(original, 4, u16(encoded, 4))
      original(2) = ((original(2) & ~1) | (encoded(2) & 1)).toByte
    if old.italic != font.italic then original(2) = ((original(2) & ~2) | (encoded(2) & 2)).toByte
    if old.strike != font.strike then original(2) = ((original(2) & ~8) | (encoded(2) & 8)).toByte
    if old.script != font.script then System.arraycopy(encoded, 6, original, 6, 2)
    if old.underline != font.underline then original(8) = encoded(8)
    if old.color != font.color then System.arraycopy(encoded, 12, original, 12, 8)
    if old.name == font.name then original
    else
      original.take(20) ++ encoded.drop(
        20
      ) // selecting an explicit name overrides the theme font scheme

  private def mergeBorder(
    original: Array[Byte],
    old: Border,
    border: Border,
    encoded: Array[Byte]
  ): Array[Byte] =
    val flags = original(0) & 255
    val down =
      if old.diagonal.down == border.diagonal.down then flags
      else if border.diagonal.down then flags | 1
      else flags & ~1
    val up =
      if old.diagonal.up == border.diagonal.up then down
      else if border.diagonal.up then down | 2
      else down & ~2
    original(0) = up.toByte
    Vector(
      (old.top, border.top, 1),
      (old.bottom, border.bottom, 11),
      (old.left, border.left, 21),
      (old.right, border.right, 31),
      (old.diagonal.side, border.diagonal.side, 41)
    ).foreach { (before, after, at) =>
      // Blxf.dg is one byte. Retain its neighboring reserved byte, and the original BrtColor
      // bytes (including cached RGB) when changing only the line style.
      if before.style != after.style then original(at) = encoded(at)
      if before.color != after.color then System.arraycopy(encoded, at + 2, original, at + 2, 8)
    }
    original

  private final case class Patch(start: Int, end: Int, replacement: Array[Byte])
  private def rewrite(source: Array[Byte], layout: Layout, tables: Tables): XLResult[Array[Byte]] =
    ordered
      .traverse { s =>
        val t = tables.rows(s)
        if t.added.isEmpty then Right(Vector.empty[Patch])
        else
          val items =
            Biff12Out.encode(out => t.added.foreach(b => out.record(sectionItem(s), b.toArray)))
          (layout.starts.get(s), layout.ends.get(s)) match
            case (Some(start), Some(end)) =>
              val insert =
                if s == Fonts then t.original.lastOption.fold(start.endOffset)(_.endOffset)
                else end.frameOffset
              Right(
                Vector(
                  Patch(
                    start.payloadOffset,
                    start.payloadOffset + 4,
                    Biff12Out.encode(_.int(t.size))
                  ),
                  Patch(insert, insert, items)
                )
              )
            case (None, None) =>
              ordered
                .dropWhile(_ != s)
                .flatMap(layout.starts.get)
                .headOption
                .toRight(error(s"missing following style collection for $s"))
                .map { before =>
                  val group = Biff12Out.encode { out =>
                    out.record(s, Biff12Out.encode(_.int(t.size)))
                    out.bytes(items)
                    out.record(s + 1)
                  }
                  Vector(Patch(before.frameOffset, before.frameOffset, group))
                }
            case _ => Left(error(s"incomplete styles collection $s"))
      }
      .map { groups =>
        val patches = groups.flatten.sortBy(p => (p.start, p.end))
        if patches.isEmpty then source.clone()
        else
          val out = new java.io.ByteArrayOutputStream()
          val last = patches.foldLeft(0) { (position, p) =>
            out.write(source, position, p.start - position)
            out.write(p.replacement, 0, p.replacement.length)
            p.end
          }
          out.write(source, last, source.length - last)
          out.toByteArray
      }
