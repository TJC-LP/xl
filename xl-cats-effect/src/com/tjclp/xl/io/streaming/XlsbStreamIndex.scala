package com.tjclp.xl.io.streaming

import java.io.{InputStream, OutputStream}
import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbParts}

/**
 * Rebuild the derived worksheet index, holding the first cell of each 1024-column segment in the
 * current 32-row block only. All coordinates are actual physical worksheet byte positions.
 */
private[io] object XlsbStreamIndex:
  final case class Scan(dimension: Option[CellRange], dimensionAt: Option[Long])
  def scan(path: String, in: InputStream, out: OutputStream, config: ReaderConfig): Scan =
    def bad(what: String): Nothing = throw XLException(XLError.ParseError(path, what))
    val frames = new XlsbRawRecords(path, in, config)
    var grid = false
    var gridBase = 0L
    var row = -1
    var previous = -1
    var block = -1
    var written = 0L
    var minRow = Int.MaxValue; var maxRow = -1; var minCol = Int.MaxValue; var maxCol = -1
    var dimension = Option.empty[Long]
    val offsets = mutable.LinkedHashMap.empty[Int, mutable.LinkedHashMap[Int, Long]]
    def record(kind: Int, bytes: Array[Byte]): Unit =
      val b = Biff12Out.encode(_.record(kind, bytes)); out.write(b); written += b.length
    def flush(which: Int): Unit =
      val first = offsets.valuesIterator.flatMap(_.valuesIterator).nextOption()
      val start = which * 32
      record(
        42,
        Biff12Out.encode { p =>
          p.int(start); p.int(start + 32); p.int(first.fold(0)(_ => (written + 26).toInt));
          p.int(0); p.long(0)
        }
      )
      first.foreach { firstCell =>
        // Excel normally chooses BrtBeginSheetData as the base. Move the base into the block
        // only for a >4 GiB worksheet whose later cells exceed the unsigned relative offset.
        val latest = offsets.valuesIterator.flatMap(_.valuesIterator).maxOption.getOrElse(firstCell)
        val base = if latest - gridBase <= 0xffffffffL then gridBase else firstCell
        record(
          40,
          Biff12Out.encode { p =>
            p.int(offsets.keysIterator.foldLeft(0)((mask, r) => mask | (1 << (r % 32))))
            p.long(base)
            offsets.valuesIterator.foreach(m =>
              p.short(m.keysIterator.foldLeft(0)((mask, c) => mask | (1 << c)))
            )
            offsets.valuesIterator.foreach(_.valuesIterator.foreach { off =>
              val delta = off - base
              if delta < 0 || delta > 0xffffffffL then bad("index span exceeds 32-bit offset")
              p.int(delta.toInt)
            })
          }
        )
      }
      offsets.clear()
    val std = ByteOrder.LITTLE_ENDIAN
    var metadataStart = Option.empty[Long]
    frames.foreach { f =>
      val cellStart = metadataStart.getOrElse(f.start)
      if f.semantic then metadataStart = Option.when(grid && Biff12.cellMetadata(f.kind))(cellStart)
      f.kind match
        case 148 if f.semantic =>
          val at = f.position
          XlsbParts
            .checkDimensionSize(f.size, why => XLError.ParseError(s"$path byte ${f.start}", why))
            .fold(e => throw XLException(e), identity)
          XlsbParts.dimension(f.record()).fold(e => throw XLException(e), identity)
          dimension = Some(at)
        case 145 if f.semantic => grid = true; gridBase = f.start; f.skip()
        case 146 if f.semantic => grid = false; f.skip()
        case 0 if f.semantic && grid =>
          val next = ByteBuffer.wrap(f.prefix(4)).order(std).getInt(0)
          if next <= row || next > Row.MaxIndex0 then bad("invalid row order in index")
          row = next; previous = -1; f.skip()
        case n if f.semantic && grid && Biff12.cell(n) =>
          val col = f.column(previous); previous = col
          if row < 0 || col < 0 || col > Column.MaxIndex0 then bad("invalid coordinate in index")
          if block != row / 32 then
            if block >= 0 then flush(block)
            block = row / 32
          val r = offsets.getOrElseUpdate(row, mutable.LinkedHashMap.empty)
          r.getOrElseUpdate(col / 1024, cellStart)
          minRow = minRow.min(row); maxRow = row; minCol = minCol.min(col); maxCol = maxCol.max(col)
          f.skip()
        case _ => f.skip()
    }
    flush(block.max(0)); out.write(Biff12Out.encode(_.record(277)))
    Scan(
      Option.when(maxRow >= 0)(CellRange(ARef.from0(minCol, minRow), ARef.from0(maxCol, maxRow))),
      dimension
    )
