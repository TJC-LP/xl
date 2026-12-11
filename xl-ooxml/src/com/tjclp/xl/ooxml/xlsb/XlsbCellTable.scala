package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.Cell
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.Sheet

/**
 * Insert and remove actual grid records. Original cells and row properties survive byte-for-byte
 * outside the edited coordinates. Newly inserted cells precede the next cell's metadata prefix.
 */
private[xl] object XlsbCellTable:
  type Encoder = (Cell, Array[Byte], Option[Biff12.Record]) => XLResult[Array[Byte]]
  import XlsbRecordEdits.{Replacement, Worksheet}
  private final case class Stored(
    record: Biff12.Record,
    decoded: Biff12.Record,
    column: Int,
    prefix: Int
  )

  def edit(
    path: String,
    original: Array[Byte],
    before: Sheet,
    after: Sheet,
    edits: Map[ARef, Option[Cell]],
    encode: Encoder
  ): XLResult[Worksheet] = boundary:
    def read[A](value: XLResult[A]): A = value.fold(e => break(Left(e)), identity)
    if edits.keysIterator.exists(a =>
        a.row.index0 < 0 || a.row.index0 > Row.MaxIndex0 || a.col.index0 < 0 || a.col.index0 > Column.MaxIndex0
      )
    then break(Left(XLError.InvalidWorkbook("edited coordinate is outside the XLSB grid")))
    val byRow = edits.toVector.groupMap(_._1.row.index0)(kv => (kv._1.col.index0, kv._2))
    val pendingRows = mutable.TreeSet.from(byRow.keys)
    val occupancyChanged = edits.exists((ref, cell) => before.cells.contains(ref) != cell.isDefined)
    val rowPrefixes =
      if occupancyChanged then read(XlsbFontMetrics.prefixes(path, original))
      else XlsbFontMetrics.RowPrefixes(None, Map.empty)
    val newDescent = rowPrefixes.default.map(p => read(XlsbFontMetrics.rowEnvelope(p)))
    val changes = mutable.ArrayBuffer.empty[Replacement]
    val stored = mutable.ArrayBuffer.empty[Stored]
    var header = Option.empty[Biff12.Record]
    var current = -1
    var previousColumn = -1
    var prefix = Option.empty[Int]
    var inside = false
    var shared = 0
    var dimension = Option.empty[Biff12.Record]

    def emptyHeader(col: Int) = Biff12Out.encode { p => p.int(col); p.int(0) }
    def rowHeader(row: Int, source: Option[Biff12.Record], columns: Vector[Int]): Array[Byte] =
      val spans = columns.groupBy(_ / 1024).toVector.sortBy(_._1).map(_._2)
      val bytes = Biff12Out.encode { p =>
        source match
          case Some(r) =>
            if r.payloadSize < 17 then break(Left(r.invalid("truncated row header")))
            p.bytes(r.payloadBytes.take(13))
          case None =>
            p.int(row); p.int(0)
            val twips = math.round(after.defaultRowHeight.getOrElse(15.0) * 20.0).toInt
            p.short(twips); p.short(0); p.byte(0)
        p.int(spans.size)
        spans.foreach { cols => p.int(cols.min); p.int(cols.max) }
      }
      Biff12Out.encode(_.record(0, bytes))

    def addRow(row: Int, at: Int): Unit =
      val cells = byRow(row).sortBy(_._1).collect { case (col, Some(c)) => col -> c }
      if cells.nonEmpty then
        val bytes = Biff12Out.encode { out =>
          newDescent.foreach(out.bytes)
          out.bytes(rowHeader(row, None, cells.map(_._1)))
          cells.foreach { (col, c) =>
            val encoded = read(encode(c, emptyHeader(col), None));
            if encoded(0) == 7 then shared -= 1; out.bytes(encoded)
          }
        }
        changes += Replacement(at, at, bytes)

    def finish(at: Int): Unit = header.foreach { h =>
      val actions = byRow(current).toMap
      var differingOccupancy = false
      val originalCols = stored.iterator.map(_.column).toSet
      val occupancyChangedInRow = actions.exists((col, c) => originalCols(col) != c.isDefined)
      val additions = byRow(current)
        .collect { case (c, Some(cell)) if !originalCols(c) => c -> cell }
        .sortBy(_._1)
        .iterator
        .buffered
      def insertBefore(nextCol: Int, pos: Int): Unit =
        while additions.hasNext && additions.head._1 < nextCol do
          val (col, cell) = additions.next()
          val encoded = read(encode(cell, emptyHeader(col), None));
          if encoded(0) == 7 then shared -= 1
          changes += Replacement(pos, pos, encoded)
          differingOccupancy = true
      stored.foreach { old =>
        val r = old.record
        insertBefore(old.column, old.prefix)
        if Biff12.shortCell(r.kind) && !actions.contains(old.column) && occupancyChangedInRow
        then
          changes += Replacement(
            r.frameOffset,
            r.endOffset,
            Biff12Out.encode(_.record(old.decoded.kind, old.decoded.payloadBytes))
          )
        actions.get(old.column).foreach { change =>
          if old.decoded.kind == 7 then shared += 1
          change match
            case None =>
              differingOccupancy = true
              changes += Replacement(old.prefix, r.endOffset, Array.emptyByteArray)
            case Some(cell) =>
              val frame = read(encode(cell, old.decoded.payloadBytes.take(8), Some(old.decoded)))
              if frame(0) == 7 then shared -= 1
              changes += Replacement(r.frameOffset, r.endOffset, frame)
        }
      }
      insertBefore(Int.MaxValue, at)
      if differingOccupancy then
        val columns = after.cells
          .inRange(CellRange(ARef.from0(0, current), ARef.from0(Column.MaxIndex0, current)))
          .map(_.col.index0)
          .toVector
        changes += Replacement(h.frameOffset, h.endOffset, rowHeader(current, header, columns))
    }

    read(Biff12.fold(path, original, 129, 130, ()) { (_, r) =>
      r.kind match
        case 148 => read(XlsbParts.dimension(r)); dimension = Some(r)
        case 145 => inside = true
        case 0 if inside =>
          val insertAt = rowPrefixes.starts.getOrElse(r.frameOffset, r.frameOffset)
          finish(insertAt)
          current = read(r.int(0)); previousColumn = -1
          pendingRows.rangeUntil(current).toVector.foreach { i =>
            pendingRows.remove(i); addRow(i, insertAt)
          }
          header = Option.when(pendingRows.remove(current))(r)
          stored.clear(); prefix = None
        case 49 | 50 if inside && header.nonEmpty =>
          if prefix.isEmpty then prefix = Some(r.frameOffset)
        case k if inside && header.nonEmpty && Biff12.cell(k) =>
          val decoded = read(r.explicitCell(previousColumn + 1))
          previousColumn = read(decoded.int(0))
          stored += Stored(r, decoded, previousColumn, prefix.getOrElse(r.frameOffset));
          prefix = None
        // SourceGroups already materialized each edited shared member by its PtgExp pointer.
        // Other cells can occupy the same shared bounding rectangle.
        case 426 | 428 =>
          val firstRow = read(r.int(0)); val lastRow = read(r.int(4))
          val firstCol = read(r.int(8)); val lastCol = read(r.int(12))
          if edits.exists { (a, c) =>
              val old = before.cells.get(a).map(_.value)
              val next = c.map(_.value)
              a.row.index0 >= firstRow && a.row.index0 <= lastRow && a.col.index0 >= firstCol &&
              a.col.index0 <= lastCol && old != next && !XlsbEditedCell.cacheOnly(old, next) &&
              // #949: a legacy array member's new element is a cache update of its PtgExp
              !(r.kind == 426 && XlsbEditedCell.valueOnly(old, next))
            }
          then
            break(
              Left(
                XLError.UnsupportedCapability(
                  "edit XLSB formula group",
                  "shared, array or data-table range",
                  "replace the formula group as a unit"
                )
              )
            )
        case 146 if inside =>
          finish(r.frameOffset)
          pendingRows.foreach(row => addRow(row, r.frameOffset))
          pendingRows.clear()
          inside = false
        case _ => ()
      Right(())
    })
    if pendingRows.nonEmpty then break(Left(XLError.InvalidWorkbook(s"$path missing sheet data")))
    dimension.filter(_ => occupancyChanged).foreach { r =>
      val range = after.cells.extent.getOrElse(CellRange(ARef.from0(0, 0), ARef.from0(0, 0)))
      val payload = Biff12Out.encode { p =>
        p.int(range.start.row.index0); p.int(range.end.row.index0)
        p.int(range.start.col.index0); p.int(range.end.col.index0)
      }
      changes += Replacement(r.frameOffset, r.endOffset, Biff12Out.encode(_.record(148, payload)))
    }
    val cuts = changes.toVector.sortBy(c => (c.from, c.until))
    if cuts.zip(cuts.drop(1)).exists((a, b) => a.until > b.from) then
      Left(XLError.InvalidWorkbook("overlapping source cell records"))
    else
      Right(
        new Worksheet(
          XlsbRecordEdits.replace(original, cuts),
          shared,
          cuts,
          original.length,
          occupancyChanged
        )
      )

  /**
   * Rebuild the optional worksheet index after occupancy changes. Offset fields point to the first
   * actual cell in each populated 1024-column segment of each 32-row block.
   */
  // Keep row, column and metadata offsets in local cursors during the single pass over cells.
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def index(path: String, bytes: Array[Byte]): XLResult[Array[Byte]] =
    final case class RowIndex(row: Int, first: mutable.LinkedHashMap[Int, Int])
    val rows = mutable.ArrayBuffer.empty[RowIndex]
    var row = Option.empty[RowIndex]
    var inside = false
    var base = 0
    var lastCol = -1
    var metadataStart = Option.empty[Int]
    Biff12
      .fold(path, bytes, 129, 130, ()) { (_, r) =>
        val cellStart = metadataStart.getOrElse(r.frameOffset)
        metadataStart = Option.when(inside && Biff12.cellMetadata(r.kind))(cellStart)
        r.kind match
          case 145 => inside = true; base = r.frameOffset; Right(())
          case 146 => inside = false; Right(())
          case 0 if inside =>
            r.int(0)
              .map(i => {
                lastCol = -1; val next = RowIndex(i, mutable.LinkedHashMap.empty); rows += next;
                row = Some(next)
              })
          case k if inside && Biff12.cell(k) =>
            (if Biff12.shortCell(k) then Right(lastCol + 1) else r.int(0)).map { col =>
              lastCol = col; row.foreach(_.first.getOrElseUpdate(col / 1024, cellStart))
            }
          case _ => Right(())
      }
      .map { _ =>
        val groups = rows.filter(_.first.nonEmpty).toVector.groupBy(_.row / 32)
        val blocks =
          if groups.isEmpty then Vector(0 -> Vector.empty[RowIndex])
          else groups.toVector.sortBy(_._1)
        Biff12Out.encode { out =>
          var position = 0
          blocks.foreach { (block, group) =>
            val start = block * 32
            out.record(
              42,
              Biff12Out.encode { p =>
                p.int(start); p.int(start + 32); p.int(if group.isEmpty then 0 else position + 26)
                p.int(0); p.long(0)
              }
            )
            position += 26
            if group.nonEmpty then
              val rb = Biff12Out.encode(
                _.record(
                  40,
                  Biff12Out.encode { p =>
                    p.int(group.foldLeft(0)((mask, r) => mask | (1 << (r.row % 32))))
                    p.long(base.toLong)
                    group.foreach(r =>
                      p.short(r.first.keysIterator.foldLeft(0)((mask, c) => mask | (1 << c)))
                    )
                    group
                      .foreach(r => r.first.valuesIterator.foreach(offset => p.int(offset - base)))
                  }
                )
              )
              out.bytes(rb); position += rb.length
          }
          out.record(277)
        }
      }
