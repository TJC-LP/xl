package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.addressing.{ARef, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.sheets.{CellStore, Sheet}

/** The workbook, SST and worksheet records needed for an XLSB values import. */
private[xl] object XlsbParts:
  final case class Tab(name: SheetName, relId: String, visibility: Option[String])
  final case class Book(tabs: Vector[Tab] = Vector.empty, date1904: Boolean = false)

  def workbook(path: String, bytes: Array[Byte]): XLResult[Book] =
    Biff12
      .fold(path, bytes, 131, 132, Book()) { (book, r) =>
        r.kind match
          case 153 => r.int(0).map(flags => book.copy(date1904 = (flags & 1) != 0)) // BrtWbProp
          case 156 => // BrtBundleSh
            for
              state <- r.int(0)
              visibility <- state match
                case 0 => Right(None)
                case 1 => Right(Some("hidden"))
                case 2 => Right(Some("veryHidden"))
                case _ => Left(r.invalid(s"invalid sheet state $state"))
              id <- r.string(8, 255)
              text <- r.string(12 + 2 * id.length, 31)
              name <- SheetName(text).left.map(reason => XLError.InvalidSheetName(text, reason))
            yield book.copy(tabs = book.tabs :+ Tab(name, id, visibility))
          case _ => Right(book)
      }
      .flatMap { book =>
        if book.tabs.isEmpty then Left(XLError.InvalidWorkbook("XLSB workbook has no sheets"))
        else if book.tabs
            .distinctBy(_.name.value.toLowerCase(java.util.Locale.ROOT))
            .size != book.tabs.size
        then Left(XLError.InvalidWorkbook("duplicate XLSB sheet name"))
        else Right(book)
      }

  def strings(path: String, bytes: Array[Byte], limit: Int): XLResult[Vector[String]] =
    Biff12.fold(path, bytes, 159, 160, Vector.empty[String]) { (items, r) =>
      if r.kind == 19 then
        r.string(1, limit).map(items :+ _) // BrtSSTItem, RichStr flags precede text
      else Right(items)
    }

  private val errors = Map(
    0x00 -> CellError.Null,
    0x07 -> CellError.Div0,
    0x0f -> CellError.Value,
    0x17 -> CellError.Ref,
    0x1d -> CellError.Name,
    0x24 -> CellError.Num,
    0x2a -> CellError.NA,
    0x2b -> CellError.GettingData
  )

  private def cellValue(
    r: Biff12.Record,
    strings: Vector[String],
    limit: Int
  ): XLResult[CellValue] =
    def number(n: Double): XLResult[CellValue] =
      Either.cond(
        n.isFinite,
        CellValue.Number(BigDecimal.decimal(n)),
        r.invalid("non-finite number")
      )

    r.kind match
      case 1 => Right(CellValue.Empty)
      case 2 => // RkNumber: signed 30-bit integer or high 30 bits of an IEEE double
        r.int(8).flatMap { rk =>
          val n =
            if (rk & 2) != 0 then (rk >> 2).toDouble
            else java.lang.Double.longBitsToDouble((rk & ~3).toLong << 32)
          number(if (rk & 1) != 0 then n / 100.0 else n)
        }
      case 3 | 11 =>
        r.byte(8)
          .flatMap(code =>
            errors
              .get(code)
              .map(CellValue.Error.apply)
              .toRight(r.invalid(s"unknown error code $code"))
          )
      case 4 | 10 =>
        r.byte(8)
          .flatMap(b =>
            Either.cond(b <= 1, CellValue.Bool(b == 1), r.invalid(s"invalid boolean $b"))
          )
      case 5 | 9 => r.double(8).flatMap(number)
      case 6 | 8 => r.string(8, limit).map(CellValue.Text.apply)
      case 7 =>
        r.int(8)
          .flatMap(i =>
            strings
              .lift(i)
              .map(CellValue.Text.apply)
              .toRight(r.invalid(s"missing shared string $i"))
          )
      case 62 => r.string(9, limit).map(CellValue.Text.apply) // BrtCellRString
      case _ => Left(r.invalid("unsupported cell record"))

  def worksheet(
    path: String,
    bytes: Array[Byte],
    name: SheetName,
    strings: Vector[String],
    config: ReaderConfig
  ): XLResult[Sheet] =
    val cells = CellStore.newBuilder
    // A negative row means the sheetData block has no current BrtRowHdr.
    final case class Rows(
      inside: Boolean = false,
      finished: Boolean = false,
      row: Int = -1,
      count: Long = 0
    )
    Biff12
      .fold(path, bytes, 129, 130, Rows()) { (state, r) =>
        r.kind match
          case 145 if !state.inside && !state.finished => Right(state.copy(inside = true))
          case 146 if state.inside => Right(state.copy(inside = false, finished = true))
          case 145 | 146 => Left(r.invalid("unexpected sheetData boundary"))
          case 0 if state.inside =>
            r.int(0)
              .flatMap(row =>
                Either.cond(
                  row >= 0 && row <= Row.MaxIndex0,
                  state.copy(row = row),
                  r.invalid(s"invalid row $row")
                )
              )
          case k if (k >= 1 && k <= 11) || k == 62 =>
            for
              _ <- Either.cond(
                state.inside && state.row >= 0,
                (),
                r.invalid("cell without a current row")
              )
              _ <- Either.cond(
                config.maxCellCount <= 0 || state.count < config.maxCellCount,
                (),
                XLError.SecurityError(s"$path exceeds cell limit ${config.maxCellCount}")
              )
              col <- r.int(0)
              _ <- Either.cond(
                col >= 0 && col <= Column.MaxIndex0,
                (),
                r.invalid(s"invalid column $col")
              )
              _ <- r.int(4) // rest of the eight-byte Cell header, including its style reference
              value <- cellValue(r, strings, config.maxStringLength)
            yield
              cells += Cell(ARef.from0(col, state.row), value)
              state.copy(count = state.count + 1)
          case k if state.inside && k >= 12 && k <= 18 =>
            Left(r.invalid("unsupported short cell record"))
          case _ => Right(state)
      }
      .flatMap(state =>
        Either.cond(
          state.finished,
          Sheet(name, cells.result()),
          XLError.ParseError(path, "missing complete sheetData")
        )
      )
