package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.units.StyleId

private[xlsb] object XlsbLayoutReader:
  import XlsbStyleRecords.u16

  /** Within a view collection, XL projects the first book view into SheetView. */
  private final case class State(
    sheet: Sheet,
    seenView: Boolean = false,
    currentView: Boolean = false,
    lastColumn: Int = -1
  )

  def read(path: String, bytes: Array[Byte], sheet: Sheet): XLResult[Sheet] =
    XlsbWorksheetSpans
      .foldOutsideViews(path, bytes, State(sheet)) { (state, r) =>
        val s = state.sheet
        r.kind match
          case 535 | 678 =>
            XlsbProtection.read(r, XlsbProtection.Owner.Sheet).flatMap { attrs =>
              val merged = s.protection
                .map(com.tjclp.xl.ooxml.ProtectionXml.attrs)
                .getOrElse(Map.empty) ++ attrs
              com.tjclp.xl.ooxml.ProtectionXml
                .sheet(com.tjclp.xl.ooxml.XmlUtil.elem("sheetProtection", merged.toSeq*)())
                .map(p => state.copy(sheet = s.copy(protection = Some(p))))
            }
          case 147 =>
            for
              flags <- r.u16(0)
              tab <- XlsbStyles.color(r, 3, Vector.empty)
            yield state.copy(sheet =
              s.copy(
                tabColor = tab,
                pageSetup =
                  if (flags & 0x100) != 0 then
                    Some(s.pageSetup.getOrElse(PageSetup.default).copy(fitToPage = Some(true)))
                  else s.pageSetup
              )
            )
          case 137 if !state.seenView =>
            sheetView(r).map(v =>
              state
                .copy(sheet = s.copy(viewSettings = Some(v)), seenView = true, currentView = true)
            )
          case 138 => Right(state.copy(currentView = false))
          case 151 if state.currentView =>
            freezePane(r).map(p => state.copy(sheet = s.copy(freezePane = p)))
          case 485 =>
            for
              width <- r.int(0)
              base <- r.u16(4)
              height <- r.u16(6)
              flags <- r.u16(8)
              _ <- Either.cond(
                width >= -1 && width <= 65535 && base <= 255,
                (),
                r.invalid("invalid default column width")
              )
            yield state.copy(sheet =
              s.copy(
                defaultColumnWidth = Option.when(width != -1)(width / 256.0),
                baseColumnWidth = Some(base),
                defaultRowHeight = Option.when((flags & 1) != 0)(height / 20.0)
              )
            )
          case 60 =>
            column(r, s).flatMap { (first, last, props) =>
              Either.cond(
                first > state.lastColumn,
                state.copy(
                  lastColumn = last,
                  sheet = s.copy(columnProperties =
                    s.columnProperties ++ (first to last).iterator
                      .map(i => Column.from0(i) -> props)
                  )
                ),
                r.invalid("overlapping or out-of-order column formatting")
              )
            }
          case 0 =>
            row(r, s).map { (row0, props) =>
              if props == RowProperties() then state
              else
                state.copy(sheet =
                  s.copy(rowProperties = s.rowProperties.updated(Row.from0(row0), props))
                )
            }
          case 176 =>
            range(r, 0).map(v => state.copy(sheet = s.copy(mergedRanges = s.mergedRanges + v)))
          case 476 =>
            (0 until 6).toVector.traverse(i => r.double(i * 8)).flatMap { m =>
              Either
                .cond(m.forall(x => x.isFinite && x >= 0), (), r.invalid("invalid page margins"))
                .map(_ =>
                  changePage(state)(
                    _.copy(margins = Some(PageMargins(m(0), m(1), m(2), m(3), m(4), m(5))))
                  )
                )
            }
          case 477 =>
            r.byte(0)
              .map(flags => changePage(state)(_.copy(printOptions = XlsbPageSetup.options(flags))))
          case 478 =>
            for
              paper <- r.int(0)
              scale <- r.int(4)
              width <- r.int(24)
              height <- r.int(28)
              flags <- r.u16(32)
              _ <- Either.cond(
                (scale == 0 || (scale >= 10 && scale <= 400)) && width >= 0 && height >= 0,
                (),
                r.invalid("invalid page scaling")
              )
            yield changePage(state) { setup =>
              val size = PaperSize.fromCode(paper)
              setup.copy(
                paperSize = size,
                unmodeledPaperCode = Option.when(size.isEmpty)(paper),
                fitToPage = Some(setup.fitToPage.getOrElse(false)),
                scale = if scale == 0 then PageSetup.default.scale else scale,
                fitToWidth = Some(width),
                fitToHeight = Some(height),
                orientation = Option
                  .when((flags & 64) == 0)(if (flags & 2) != 0 then "landscape" else "portrait")
              )
            }
          case 479 => headerFooter(r).map(h => changePage(state)(_.copy(headerFooter = Some(h))))
          case _ => Right(state)
      }
      .map(state => explicitDefaultXfs(state.sheet))

  /**
   * Every physical Cell/ShortCell has an XF index. Keep an explicit zero when dropping it would
   * make an existing value or blank inherit a different row/column format in the model.
   */
  private def explicitDefaultXfs(s: Sheet): Sheet =
    val rows = s.rowProperties.flatMap((r, p) => p.styleId.map(r -> _))
    val cols = s.columnProperties.flatMap((c, p) => p.styleId.map(c -> _))
    if !rows.valuesIterator.exists(_.value != 0) && !cols.valuesIterator.exists(_.value != 0) then s
    else
      val updated = s.cells.iterator.foldLeft(s.cells) { (cells, c) =>
        if c.styleId.isEmpty && rows.get(c.row).orElse(cols.get(c.col)).exists(_.value != 0) then
          cells.updated(c.copy(styleId = Some(StyleId(0))))
        else cells
      }
      if updated eq s.cells then s else s.copy(cells = updated)

  private def changePage(state: State)(f: PageSetup => PageSetup): State =
    state.copy(sheet =
      state.sheet.copy(pageSetup = Some(f(state.sheet.pageSetup.getOrElse(PageSetup.default))))
    )

  private def ref(r: Biff12.Record, row: Int, col: Int): XLResult[ARef] =
    Either.cond(
      row >= 0 && row <= Row.MaxIndex0 && col >= 0 && col <= Column.MaxIndex0,
      ARef.from0(col, row),
      r.invalid(s"invalid grid coordinates ($row, $col)")
    )

  private def range(r: Biff12.Record, o: Int): XLResult[CellRange] = for
    low <- r.int(o)
    high <- r.int(o + 4)
    first <- r.int(o + 8)
    last <- r.int(o + 12)
    a <- ref(r, low, first)
    b <- ref(r, high, last)
    _ <- Either.cond(low <= high && first <= last, (), r.invalid("reversed cell range"))
  yield CellRange(a, b)

  private def row(r: Biff12.Record, sheet: Sheet): XLResult[(Int, RowProperties)] = for
    idx <- r.int(0)
    xf <- r.int(4)
    height <- r.u16(8)
    flags <- r.u16(10)
    count <- r.int(13)
    _ <- Either.cond(
      idx >= 0 && idx <= Row.MaxIndex0 && count >= 0 && count <= 16,
      (),
      r.invalid("invalid row header")
    )
    _ <- if count == 0 then Right(()) else r.int(13 + 8 * count).map(_ => ())
    styled = (flags & 0x4000) != 0
    _ <- Either.cond(
      !styled || (xf >= 0 && xf < sheet.styleRegistry.size),
      (),
      r.invalid(s"invalid row XF $xf")
    )
    _ <- Either.cond((flags & 0x2000) == 0 || height <= 8192, (), r.invalid("invalid row height"))
    level = (flags >> 8) & 7
  yield idx -> RowProperties(
    Option.when((flags & 0x2000) != 0)(height / 20.0),
    (flags & 0x1000) != 0,
    Option.when(styled)(StyleId(xf)),
    Option.when(level > 0)(level),
    (flags & 0x800) != 0
  )

  private def column(r: Biff12.Record, sheet: Sheet): XLResult[(Int, Int, ColumnProperties)] = for
    first <- r.int(0)
    last <- r.int(4)
    width <- r.int(8)
    xf <- r.int(12)
    flags <- r.u16(16)
    _ <- Either.cond(
      first >= 0 && first <= last && last <= Column.MaxIndex0 && width >= 0 && width <= 65535,
      (),
      r.invalid("invalid column span or width")
    )
    _ <- Either.cond(
      xf >= 0 && xf < sheet.styleRegistry.size,
      (),
      r.invalid(s"invalid column XF $xf")
    )
    level = (flags >> 8) & 7
  yield (
    first,
    last,
    ColumnProperties(
      Some(width / 256.0),
      (flags & 1) != 0,
      Option.when(xf != 0)(StyleId(xf)),
      Option.when(level > 0)(level),
      (flags & 0x1000) != 0,
      customWidth = (flags & 2) != 0
    )
  )

  private def sheetView(r: Biff12.Record): XLResult[SheetView] = for
    flags <- r.u16(0)
    kind <- r.int(2)
    view <- Vector("normal", "pageBreakPreview", "pageLayout")
      .lift(kind)
      .toRight(r.invalid(s"unknown view $kind"))
    row <- r.int(6)
    col <- r.int(10)
    top <- ref(r, row, col)
    scales <- XlsbViewScales.read(r)
    _ <- r.int(26)
    _ <- Either.cond(
      SheetView.validZoom(scales.active),
      (),
      r.invalid("invalid view zoom")
    )
  yield SheetView(
    (flags & 4) != 0,
    Some(scales.active),
    Some((flags & 64) != 0),
    Some(view),
    scales.remembered(scales.normal),
    scales.remembered(scales.preview),
    Option.when(row != 0 || col != 0)(top),
    scales.remembered(scales.layout)
  )

  private def freezePane(r: Biff12.Record): XLResult[Option[FreezePane]] = for
    x <- r.double(0)
    y <- r.double(8)
    row <- r.int(16)
    col <- r.int(20)
    flags <- r.byte(28)
    top <- ref(r, row, col)
    pane <-
      if (flags & 1) == 0 then Right(None)
      else
        for
          _ <- Either.cond(
            x.isWhole && y.isWhole && x >= 0 && x <= Column.MaxIndex0 && y >= 0 && y <= Row.MaxIndex0,
            (),
            r.invalid("invalid frozen pane dimensions")
          )
          anchor <- ref(r, y.toInt, x.toInt)
        yield Some(FreezePane.At(anchor, Option.when(anchor != top)(top)))
  yield pane

  private def headerFooter(r: Biff12.Record): XLResult[HeaderFooter] = for
    flags <- r.u16(0)
    fields <- (0 until 6).toVector.foldM(2 -> Vector.empty[Option[String]]) { case ((at, acc), _) =>
      r.int(at).flatMap { length =>
        if length == -1 then Right((at + 4, acc :+ None))
        else r.string(at, 255).map(s => (at + 4 + 2 * s.length, acc :+ Some(s)))
      }
    }
    v = fields._2
  yield HeaderFooter(v(0), v(1), v(2), v(3), v(4), v(5), (flags & 1) != 0, (flags & 2) != 0)
