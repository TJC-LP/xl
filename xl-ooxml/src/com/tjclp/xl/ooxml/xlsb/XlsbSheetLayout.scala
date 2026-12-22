package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.units.StyleId

/**
 * Worksheet layout in MS-XLSB §2.1.7.62. Callers insert cell data, AutoFilter, CF, validations,
 * hyperlinks and drawing references between the corresponding record groups.
 */
private[xl] object XlsbSheetLayout:
  def read(path: String, bytes: Array[Byte], sheet: Sheet): XLResult[Sheet] =
    XlsbLayoutReader.read(path, bytes, sheet)

  private def check(condition: Boolean, message: => String): XLResult[Unit] =
    Either.cond(condition, (), XLError.InvalidWorkbook(message))

  private def scaled(value: Double, scale: Int, max: Int, what: String): XLResult[Int] =
    val integer = math.round(value * scale)
    check(value.isFinite && value >= 0 && integer <= max, s"invalid XLSB $what $value").map(_ =>
      integer.toInt
    )

  private def styleId(id: Option[StyleId], remap: Map[Int, Int]): XLResult[Int] = id match
    case None => Right(0)
    case Some(local) =>
      remap
        .get(local.value)
        .filter(id => id >= 0 && id <= 65429)
        .toRight(XLError.StyleError(s"missing row or column style ${local.value}"))

  def prefix(
    sheet: Sheet,
    styleIds: Map[Int, Int],
    formulaRanges: Vector[CellRange] = Vector.empty
  ): XLResult[Array[Byte]] =
    val setup = sheet.pageSetup
    val fit =
      setup.exists(p => p.fitToPage.getOrElse(p.fitToWidth.isDefined || p.fitToHeight.isDefined))
    for
      _ <- XlsbStyleWriter.validColor(sheet.tabColor)
      _ <- check(
        sheet.baseColumnWidth.forall(n => n >= 0 && n <= 255),
        "base column width outside XLSB range"
      )
      width <- sheet.defaultColumnWidth.traverse(scaled(_, 256, 65535, "default column width"))
      height <- sheet.defaultRowHeight.traverse(scaled(_, 20, 8192, "default row height"))
      cols <- columnRecords(sheet, styleIds)
    yield Biff12Out.encode { out =>
      out.record(
        147,
        Biff12Out.encode { p =>
          p.short(0x4c9 | (if fit then 0x100 else 0))
          p.byte(2)
          XlsbStyleWriter.color(p, sheet.tabColor)
          p.int(-1)
          p.int(-1)
          p.wideString("")
        }
      )
      val bounds =
        (sheet.cells.extent.iterator ++ sheet.mergedRanges.iterator ++ formulaRanges.iterator)
          .reduceOption { (a, b) =>
            CellRange(
              ARef.from0(
                a.colStart.index0.min(b.colStart.index0),
                a.rowStart.index0.min(b.rowStart.index0)
              ),
              ARef.from0(a.colEnd.index0.max(b.colEnd.index0), a.rowEnd.index0.max(b.rowEnd.index0))
            )
          }
      out.record(
        148,
        Biff12Out.encode { p => bounds.fold(p.bytes(new Array[Byte](16)))(range(p, _)) }
      )
      if sheet.viewSettings.nonEmpty || sheet.freezePane.exists(_ != FreezePane.Remove) then
        writeView(out, sheet.viewSettings.getOrElse(SheetView.default), sheet.freezePane)
      val rowLevel =
        sheet.rowProperties.valuesIterator.flatMap(_.outlineLevel).maxOption.getOrElse(0)
      val colLevel =
        sheet.columnProperties.valuesIterator.flatMap(_.outlineLevel).maxOption.getOrElse(0)
      if width.nonEmpty || sheet.baseColumnWidth.nonEmpty || height.nonEmpty || rowLevel != 0 || colLevel != 0
      then
        out.record(
          485,
          Biff12Out.encode { p =>
            p.int(width.getOrElse(-1))
            p.short(sheet.baseColumnWidth.getOrElse(8))
            p.short(height.getOrElse(300))
            p.short(if height.isDefined then 1 else 0)
            p.byte(rowLevel)
            p.byte(colLevel)
          }
        )
      if cols.nonEmpty then
        out.record(390)
        cols.foreach(out.record(60, _))
        out.record(391)
    }

  private def range(p: Biff12Out, r: CellRange): Unit =
    p.int(r.rowStart.index0)
    p.int(r.rowEnd.index0)
    p.int(r.colStart.index0)
    p.int(r.colEnd.index0)

  private[xl] def columnRecords(
    sheet: Sheet,
    styleIds: Map[Int, Int]
  ): XLResult[Vector[Array[Byte]]] =
    val groups = sheet.columnProperties.toVector
      .sortBy(_._1.index0)
      .foldLeft(Vector.empty[(Int, Int, ColumnProperties)]) { case (acc, (c, p)) =>
        val i = c.index0
        acc.lastOption match
          case Some((start, end, same)) if same == p && i == end + 1 =>
            acc.updated(acc.size - 1, (start, i, p))
          case _ => acc :+ ((i, i, p))
      }
    groups.traverse { (start, end, col) =>
      for
        _ <- check(start >= 0 && end <= Column.MaxIndex0, "column outside XLSB grid")
        width <- scaled(
          col.width.getOrElse(SheetEdits.unsizedColumnFileWidth(sheet)),
          256,
          65535,
          "column width"
        )
        xf <- styleId(col.styleId, styleIds)
      yield Biff12Out.encode { p =>
        p.int(start)
        p.int(end)
        p.int(width)
        p.int(xf)
        p.short(
          (if col.hidden then 1 else 0) | (if col.customWidth && col.width.nonEmpty then 2 else 0) |
            (col.outlineLevel.getOrElse(0) << 8) | (if col.collapsed then 0x1000 else 0)
        )
      }
    }

  private val viewKinds = Vector("normal", "pageBreakPreview", "pageLayout")
  private def writeView(out: Biff12Out, view: SheetView, freeze: Option[FreezePane]): Unit =
    out.record(133)
    out.record(
      137,
      Biff12Out.encode { p =>
        p.short(
          0x398 | (if view.showGridLines then 4
                   else 0) | (if view.tabSelected.contains(true) then 64 else 0)
        )
        p.int(view.view.fold(0)(viewKinds.indexOf(_)))
        p.int(view.topLeftCell.fold(0)(_.row.index0))
        p.int(view.topLeftCell.fold(0)(_.col.index0))
        p.int(64) // automatic grid color
        p.short(view.zoomScale.getOrElse(100))
        p.short(view.zoomScaleNormal.getOrElse(0))
        p.short(view.zoomScaleSheetLayoutView.getOrElse(0))
        p.short(view.zoomScalePageLayoutView.getOrElse(0))
        p.int(0) // workbook view 0
      }
    )
    freeze
      .collect { case FreezePane.At(anchor, scroll) => (anchor, scroll.getOrElse(anchor)) }
      .foreach { (anchor, at) =>
        if anchor.col.index0 > 0 || anchor.row.index0 > 0 then
          out.record(
            151,
            Biff12Out.encode { p =>
              p.double(anchor.col.index0.toDouble)
              p.double(anchor.row.index0.toDouble)
              p.int(at.row.index0)
              p.int(at.col.index0)
              p.int(if anchor.col.index0 == 0 then 2 else if anchor.row.index0 == 0 then 1 else 0)
              // Desktop Excel recognizes frozen panes with both bits set. A lone
              // fFrozenNoSplit bit reopens as an unfrozen window (GH-1132).
              p.byte(3)
            }
          )
      }
    out.record(138)
    out.record(134)

  def rowHeader(
    sheet: Sheet,
    row0: Int,
    spans: Vector[(Int, Int)],
    styleIds: Map[Int, Int]
  ): XLResult[Array[Byte]] =
    rowHeader(
      row0,
      sheet.rowProperties.getOrElse(Row.from0(row0), RowProperties()),
      sheet.defaultRowHeight.getOrElse(15),
      spans,
      styleIds
    )

  def emptyRowHeader(row0: Int, defaultHeightTwips: Int): XLResult[Array[Byte]] =
    rowHeader(row0, RowProperties(), defaultHeightTwips / 20.0, Vector.empty, Map.empty)

  private def rowHeader(
    row0: Int,
    row: RowProperties,
    defaultHeight: Double,
    spans: Vector[(Int, Int)],
    styleIds: Map[Int, Int]
  ): XLResult[Array[Byte]] =
    for
      _ <- check(row0 >= 0 && row0 <= Row.MaxIndex0, "row outside XLSB grid")
      _ <- check(
        spans.size <= 16 && spans.forall((a, b) =>
          a >= 0 && a <= b && b <= Column.MaxIndex0 && a / 1024 == b / 1024
        ),
        "invalid XLSB row column spans"
      )
      height <- scaled(
        row.height.getOrElse(defaultHeight),
        20,
        8192,
        "row height"
      )
      xf <- styleId(row.styleId, styleIds)
    yield Biff12Out.encode { p =>
      p.int(row0)
      p.int(xf)
      p.short(height)
      p.short(
        (row.outlineLevel.getOrElse(0) << 8) | (if row.collapsed then 0x800 else 0) |
          (if row.hidden then 0x1000 else 0) | (if row.height.isDefined then 0x2000 else 0) |
          (if row.styleId.nonEmpty then 0x4000 else 0)
      )
      p.byte(0)
      p.int(spans.size)
      spans.foreach { (low, high) =>
        p.int(low)
        p.int(high)
      }
    }

  def merges(sheet: Sheet): XLResult[Array[Byte]] =
    val ranges = sheet.mergedRanges.toVector.sortBy(r =>
      (r.rowStart.index0, r.colStart.index0, r.rowEnd.index0, r.colEnd.index0)
    )
    check(
      ranges.forall(r =>
        r.colStart.index0 >= 0 && r.colEnd.index0 <= Column.MaxIndex0 && r.rowStart.index0 >= 0 && r.rowEnd.index0 <= Row.MaxIndex0
      ),
      "merged range outside XLSB grid"
    ).map { _ =>
      Biff12Out.encode { out =>
        if ranges.nonEmpty then
          out.record(177, Biff12Out.encode(_.int(ranges.size)))
          ranges.foreach(r => out.record(176, Biff12Out.encode(range(_, r))))
          out.record(178)
      }
    }

  def printSettings(sheet: Sheet): XLResult[Array[Byte]] =
    val page = sheet.pageSetup
    val heads = page.flatMap(_.headerFooter)
    val texts = heads
      .map(h =>
        Vector(h.oddHeader, h.oddFooter, h.evenHeader, h.evenFooter, h.firstHeader, h.firstFooter)
      )
      .getOrElse(Vector.empty)
    val margins =
      page.flatMap(_.margins).map(m => Vector(m.left, m.right, m.top, m.bottom, m.header, m.footer))
    for
      _ <- check(
        texts.forall(_.forall(_.length <= 255)),
        "XLSB print header/footer exceeds 255 code units"
      )
      _ <- check(margins.forall(_.forall(x => x.isFinite && x >= 0)), "invalid print margins")
      _ <- check(
        page.forall(p =>
          Vector(p.fitToWidth, p.fitToHeight).forall(_.forall(x => x >= 0 && x <= 32767))
        ),
        "invalid print fit dimensions"
      )
    yield Biff12Out.encode { out =>
      page.map(_.printOptions).filterNot(_ == PageSetup.default.printOptions).foreach { options =>
        out.record(477, Biff12Out.encode(_.short(XlsbPageSetup.flags(options, 0))))
      }
      margins.foreach(m => out.record(476, Biff12Out.encode(p => m.foreach(p.double))))
      page.foreach { s =>
        out.record(
          478,
          Biff12Out.encode { p =>
            p.int(s.paperCode.getOrElse(PaperSize.Letter.code))
            p.int(s.scale)
            p.int(600)
            p.int(600)
            p.int(1)
            p.int(1)
            p.int(s.fitToWidth.getOrElse(1))
            p.int(s.fitToHeight.getOrElse(1))
            p.short(s.orientation.fold(0x40)(o => if o == "landscape" then 2 else 0))
            p.int(-1)
          }
        )
      }
      heads.foreach { h =>
        out.record(
          479,
          Biff12Out.encode { p =>
            p.short(
              12 | (if h.differentOddEven then 1 else 0) | (if h.differentFirst then 2 else 0)
            )
            texts.foreach(_.fold(p.int(-1))(p.wideString))
          }
        )
        out.record(480)
      }
    }
