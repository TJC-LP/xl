package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{ArrayMode, Cell, CellError, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.styles.StyleRegistry
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.workbooks.{CalcMode, CalcPr, DefinedName}

/** The workbook, SST and worksheet records needed for an XLSB values import. */
private[xl] object XlsbParts:
  // The Excel 2007 Beta 2 BrtFileVersion has a 20-byte fixed layout. A modern
  // BrtFileVersion contains a GUID followed by four counted strings (at least 32 bytes).
  private val beta2Version = Vector[Byte](4, 4, 0xb1.toByte, 15) ++ Vector.fill(16)(0.toByte)
  private[xlsb] def isBeta2Version(r: Biff12.Record): Boolean =
    r.payloadSize == 20 && r.payloadBytes.toVector == beta2Version

  private[xlsb] def calculationFlags(r: Biff12.Record, beta2: Boolean): XLResult[Int] =
    // Excel 2007 Beta 2 ends BrtCalcProp with one flag byte. Released BIFF12 uses two.
    if beta2 then r.byte(24)
    else for low <- r.byte(24); high <- r.byte(25) yield low | (high << 8)

  final case class Tab(
    name: SheetName,
    relId: String,
    visibility: Option[String],
    sheetId: Int = 1
  ):
    /** Module sheets have a tab declaration but no sheet-data relationship. */
    def isModuleSheet: Boolean = relId.isEmpty && visibility.contains("veryHidden")
  final case class Book(
    tabs: Vector[Tab] = Vector.empty,
    date1904: Boolean = false,
    tables: XlsbFormulaTables = XlsbFormulaTables(),
    definedNames: Vector[DefinedName] = Vector.empty,
    legacyBeta2: Boolean = false,
    activeTab: Int = 0,
    calcPr: Option[CalcPr] = None,
    hasView: Boolean = false,
    protection: Option[com.tjclp.xl.protection.WorkbookProtection] = None,
    fileSharing: Option[com.tjclp.xl.protection.FileSharing] = None
  ):
    def context(
      tab: Tab,
      externalTabs: Map[String, Vector[String]] = Map.empty
    ): XlsbFormula.Context =
      tables.context(tabs, tabs.indexOf(tab), externalTabs)

  def workbook(path: String, bytes: Array[Byte], model: Boolean = false): XLResult[Book] =
    Biff12
      .fold(path, bytes, 131, 132, Book()) { (book, r) =>
        r.kind match
          case 128 =>
            Right(
              book
                .copy(legacyBeta2 = isBeta2Version(r))
            )
          case 153 => r.int(0).map(flags => book.copy(date1904 = (flags & 1) != 0)) // BrtWbProp
          case 548 | 676 if model =>
            XlsbFileSharing.read(book.fileSharing, r).map(s => book.copy(fileSharing = Some(s)))
          case 534 | 677 if model =>
            XlsbProtection.read(r, XlsbProtection.Owner.Book).flatMap { attrs =>
              val merged = book.protection
                .map(com.tjclp.xl.ooxml.ProtectionXml.attrs)
                .getOrElse(Map.empty) ++ attrs
              com.tjclp.xl.ooxml.ProtectionXml
                .book(com.tjclp.xl.ooxml.XmlUtil.elem("workbookProtection", merged.toSeq*)())
                .map(p => book.copy(protection = Some(p)))
            }
          case 158 if model && !book.hasView =>
            r.int(24).map(active => book.copy(activeTab = active.max(0), hasView = true))
          case 157 if model =>
            for
              id <- r.int(0)
              modeId <- r.int(4)
              mode <- Vector(CalcMode.Manual, CalcMode.Auto, CalcMode.AutoNoTable)
                .lift(modeId)
                .toRight(r.invalid("invalid calculation mode"))
              count <- r.int(8)
              delta <- r.double(12)
              flags <- calculationFlags(r, book.legacyBeta2)
              _ <- Either.cond(
                count >= 0 && delta.isFinite,
                (),
                r.invalid("invalid iteration settings")
              )
            yield book.copy(calcPr =
              Some(
                CalcPr(
                  (flags & 4) != 0,
                  Some(count),
                  Some(BigDecimal.decimal(delta)),
                  Some(mode),
                  Some((flags & 1) != 0),
                  Some(id)
                )
              )
            )
          case 156 => // BrtBundleSh
            for
              state <- r.int(0)
              visibility <- state match
                case 0 => Right(None)
                case 1 => Right(Some("hidden"))
                case 2 => Right(Some("veryHidden"))
                case _ => Left(r.invalid(s"invalid sheet state $state"))
              relOff = if book.legacyBeta2 then 12 else 8
              tabId <- r.int(relOff - 4)
              _ <- Either.cond(
                tabId > 0 && tabId <= 65535,
                (),
                r.invalid(s"invalid sheet id $tabId")
              )
              relLength <- r.int(relOff)
              id <-
                if relLength == -1 && state == 2 then Right("")
                else if relLength <= 0 then Left(r.invalid("invalid sheet relationship ID"))
                else r.string(relOff, 255)
              text <- r.string(relOff + 4 + 2 * id.length, 31)
              name <- SheetName(text).left.map(reason => XLError.InvalidSheetName(text, reason))
            yield book.copy(tabs = book.tabs :+ Tab(name, id, visibility, tabId))
          case _ if model => book.tables.record(r).map(t => book.copy(tables = t))
          case _ => Right(book)
      }
      .flatMap { book =>
        if book.tabs.isEmpty then Left(XLError.InvalidWorkbook("XLSB workbook has no sheets"))
        else if book.tabs
            .distinctBy(_.name.value.toLowerCase(java.util.Locale.ROOT))
            .size != book.tabs.size
        then Left(XLError.InvalidWorkbook("duplicate XLSB sheet name"))
        else if model then
          book.tables
            .definitions(book.tabs, Map.empty)
            .map(names => book.copy(definedNames = names))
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

  def cachedCellValue(
    r: Biff12.Record,
    strings: Int => Option[CellValue],
    rich: Biff12.Record => XLResult[CellValue],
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
          .flatMap(i => strings(i).toRight(r.invalid(s"missing shared string $i")))
      case 62 => rich(r) // BrtCellRString
      case _ => Left(r.invalid("unsupported cell record"))

  /** BrtWsDim contains exactly one inclusive RfX rectangle (MS-XLSB §2.4.874). */
  def checkDimensionSize(size: Int, invalid: String => XLError): XLResult[Unit] =
    Either.cond(size == 16, (), invalid(s"BrtWsDim requires 16 payload bytes, found $size"))

  def dimension(r: Biff12.Record): XLResult[CellRange] =
    checkDimensionSize(r.payloadSize, r.invalid).flatMap(_ => XlsbSheetObjects.range(r, 0))

  def worksheet(
    path: String,
    bytes: Array[Byte],
    name: SheetName,
    strings: Vector[String],
    config: ReaderConfig
  ): XLResult[Sheet] =
    readSheet(
      path,
      bytes,
      name,
      i => strings.lift(i).map(CellValue.Text.apply),
      config,
      r => r.string(9, config.maxStringLength).map(CellValue.Text.apply),
      StyleRegistry.default,
      None
    )

  /** Decode a worksheet with original style IDs, typed formulas and complete rich cell values. */
  def worksheetModel(
    path: String,
    bytes: Array[Byte],
    name: SheetName,
    strings: Vector[CellValue],
    config: ReaderConfig,
    context: XlsbFormula.Context,
    registry: StyleRegistry,
    rich: (Biff12.Record, Int) => XLResult[CellValue],
    dynamicMetadata: Map[Int, ArrayMode.Dynamic] = Map.empty
  ): XLResult[Sheet] =
    readSheet(
      path,
      bytes,
      name,
      strings.lift,
      config,
      r => rich(r, 8),
      registry,
      Some(new XlsbSheetFormulas.Groups(context)),
      dynamicMetadata
    )

  private def readSheet(
    path: String,
    bytes: Array[Byte],
    name: SheetName,
    strings: Int => Option[CellValue],
    config: ReaderConfig,
    rich: Biff12.Record => XLResult[CellValue],
    registry: StyleRegistry,
    groups: Option[XlsbSheetFormulas.Groups],
    dynamicMetadata: Map[Int, ArrayMode.Dynamic] = Map.empty
  ): XLResult[Sheet] =
    val cells = CellStore.newBuilder
    // A negative row means the sheetData block has no current BrtRowHdr.
    final case class Rows(
      inside: Boolean = false,
      finished: Boolean = false,
      row: Int = -1,
      count: Long = 0,
      metadataIndex: Int = 0,
      lastColumn: Int = -1
    )
    Biff12
      .fold(path, bytes, 129, 130, Rows()) { (state, r) =>
        r.kind match
          case 148 => dimension(r).map(_ => state)
          case 145 if !state.inside && !state.finished => Right(state.copy(inside = true))
          case 146 if state.inside => Right(state.copy(inside = false, finished = true))
          case 145 | 146 => Left(r.invalid("unexpected sheetData boundary"))
          case 0 if state.inside =>
            r.int(0)
              .flatMap(row =>
                Either.cond(
                  row >= 0 && row <= Row.MaxIndex0,
                  state.copy(row = row, metadataIndex = 0, lastColumn = -1),
                  r.invalid(s"invalid row $row")
                )
              )
          case 49 if state.inside && groups.isDefined =>
            r.int(0).map(index => state.copy(metadataIndex = index))
          case 426 | 427 | 428 if state.inside =>
            groups.fold[XLResult[Rows]](Right(state))(
              _.group(r, state.row, state.lastColumn).map(_ => state)
            )
          case k if Biff12.cell(k) =>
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
              explicit <- r.explicitCell(state.lastColumn + 1)
              col <- explicit.int(0)
              _ <- Either.cond(
                col >= 0 && col <= Column.MaxIndex0,
                (),
                r.invalid(s"invalid column $col")
              )
              header <- explicit.int(4)
              style = header & 0xffffff
              _ <- Either.cond(
                groups.isEmpty || style < registry.size,
                (),
                r.invalid(s"invalid cell style $style")
              )
              value <- cachedCellValue(explicit, strings, rich, config.maxStringLength)
              cell = Cell(
                ARef.from0(col, state.row),
                value,
                Option.when(groups.isDefined && style != 0)(StyleId(style))
              )
              typed <- groups
                .filter(_ => k >= 8 && k <= 11)
                .fold[XLResult[Cell]](Right(cell))(
                  _.cell(r, cell, dynamicMetadata.getOrElse(state.metadataIndex, ArrayMode.Legacy))
                )
            yield
              cells += typed
              state.copy(count = state.count + 1, metadataIndex = 0, lastColumn = col)
          case _ => Right(state)
      }
      .flatMap { state =>
        if !state.finished then Left(XLError.ParseError(path, "missing complete sheetData"))
        else
          val store = cells.result()
          groups
            .fold[XLResult[CellStore]](Right(store))(_.resolve(store))
            .map(resolved => Sheet(name, resolved, styleRegistry = registry))
      }
