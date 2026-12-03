package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break

import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.OoxmlComments
import com.tjclp.xl.ooxml.style.StyleIndex
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.Workbook

/** Workbook-level XF and font IDs, including rich-text runs and unstyled date cells. */
private[xlsb] final case class XlsbWriteStyles(
  index: StyleIndex,
  bySheet: Map[Int, Map[Int, Int]],
  dateStyle: Int,
  rawFonts: Map[String, Int] = Map.empty,
  extraFonts: Int = 0
):
  def fontCount: Int = index.fonts.size + extraFonts
  val fontIds: Map[Font, Int] = index.fonts.zipWithIndex.toMap

  def xf(c: Cell, sheet: Sheet, ids: Map[Int, Int]): XLResult[Int] =
    val local = c.styleId
      .orElse(sheet.rowProperties.get(c.row).flatMap(_.styleId))
      .orElse(sheet.columnProperties.get(c.col).flatMap(_.styleId))
    local match
      case Some(id) =>
        ids.get(id.value).toRight(XLError.StyleError(s"invalid XF ${id.value} at ${c.toA1}"))
      case None =>
        c.value match
          case CellValue.DateTime(_) => Right(dateStyle)
          case _ => Right(0)

  def baseFont(xf: Int): Int =
    val font = index.cellStyles(xf).font
    if font == Font.default then 0 else fontIds.getOrElse(font, 0)

private[xlsb] object XlsbWriteStyles:
  def from(wb: Workbook, comments: Map[Int, OoxmlComments]): XlsbWriteStyles =
    val dateStyle = CellStyle.default.withNumFmt(NumFmt.DateTime)
    val sheets = wb.sheets.map { sheet =>
      if sheet.cells.hasTag(CellStore.tagBit(CellStore.TagDateTime)) then
        sheet.copy(styleRegistry = sheet.styleRegistry.register(dateStyle)._1)
      else sheet
    }
    val (base, ids) = StyleIndex.fromWorkbook(wb.copy(sheets = sheets))
    val runFonts = wb.sheets.iterator.flatMap { sheet =>
      sheet.cells.iterator.flatMap { c =>
        c.value match
          case CellValue.RichText(rt) => rt.runs.iterator.flatMap(_.font)
          case _ => Iterator.empty
      }
    }
    val commentFonts = comments.toVector
      .sortBy(_._1)
      .iterator
      .flatMap(_._2.comments.iterator)
      .flatMap(_.text.runs.iterator.flatMap(_.font))
    val allFonts = (base.fonts.iterator ++ runFonts ++ commentFonts).distinct.toVector
    XlsbWriteStyles(base.copy(fonts = allFonts), ids, base.indexOf(dateStyle).value)

/** The same rich text can encode different runs under two inherited cell fonts. */
private[xlsb] final case class XlsbWriteStrings(
  indices: Map[(CellValue, Int), Int],
  part: Option[Array[Byte]]
):
  def indexOf(v: CellValue, baseFont: Int): Option[Int] =
    indices.get(XlsbWriteStrings.key(v, baseFont))

private[xlsb] object XlsbWriteStrings:
  private def key(value: CellValue, baseFont: Int): (CellValue, Int) = value match
    case CellValue.RichText(_) => value -> baseFont
    case _ => value -> 0

  def from(
    wb: Workbook,
    styles: XlsbWriteStyles,
    groups: Vector[Vector[XlsbFormulaGroups.Group]]
  ): XLResult[XlsbWriteStrings] = boundary:
    val entries = mutable.LinkedHashMap.empty[(CellValue, Int), Int]
    var count = 0L
    wb.sheets.zipWithIndex.foreach { (sheet, i) =>
      val ids = styles.bySheet.getOrElse(i, Map.empty)
      // A text cached result of an array member belongs in BrtFmlaString, not the SST.
      val cachedText = groups(i).iterator
        .filter(_.array)
        .flatMap(g => sheet.cells.inRange(g.range))
        .collect { case Cell(ref, _: CellValue.Text | _: CellValue.RichText, _, _) => ref }
        .toSet
      sheet.cells.iterator.foreach { c =>
        c.value match
          case _: CellValue.Text | _: CellValue.RichText if !cachedText(c.ref) =>
            val xf = styles.xf(c, sheet, ids).fold(e => break(Left(e)), identity)
            val k = key(c.value, styles.baseFont(xf))
            entries.getOrElseUpdate(k, entries.size)
            count += 1
          case _ => ()
      }
    }
    if count > Int.MaxValue then
      break(Left(XLError.InvalidWorkbook("XLSB shared-string count exceeds 2147483647")))
    val bytes = Option.when(entries.nonEmpty)(Biff12Out.encode { out =>
      out.record(159, Biff12Out.encode { p => p.int(count.toInt); p.int(entries.size) })
      entries.keysIterator.foreach { (v, font) =>
        val payload = XlsbRichString
          .write(v, styles.fontIds, font, styles.fontCount, None, styles.rawFonts)
          .fold(e => break(Left(e)), identity)
        out.record(19, payload)
      }
      out.record(160)
    })
    Right(XlsbWriteStrings(entries.toMap, bytes))
