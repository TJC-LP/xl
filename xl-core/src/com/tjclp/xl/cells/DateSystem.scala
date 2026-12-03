package com.tjclp.xl.cells

import java.time.LocalDateTime

/**
 * #970: the date system a workbook's serials are counted in. Excel's default 1900 system counts
 * days from 1899-12-30 with a phantom 1900-02-29 (serial 60); the 1904 system (`<workbookPr
 * date1904="1"/>`, legacy Mac Excel) counts days from 1904-01-01 with none. A number in a cell is a
 * serial in its book's system, so every date-to-serial and serial-to-date conversion a formula
 * makes must use that system, as Excel does: in a 1904 book `=DATE(2028,1,1)` is 45291, and a date
 * cell minus a stored serial counts the days between them.
 */
enum DateSystem derives CanEqual:
  case Excel1900, Excel1904

  /** True for the 1904 system: the flag `CellValue`'s conversions and the metadata use. */
  def is1904: Boolean = this == DateSystem.Excel1904

  /** `dt` as a serial (whole days plus the fraction of the day) in this system. */
  def serial(dt: LocalDateTime): Double = CellValue.dateTimeToExcelSerial(dt, is1904)

  /** `dt` as a serial, as a `BigDecimal` for arithmetic. */
  def serialNumber(dt: LocalDateTime): BigDecimal = BigDecimal(serial(dt))

  /** The date-time a serial names in this system. */
  def dateTime(serial: Double): LocalDateTime = CellValue.excelSerialToDateTime(serial, is1904)

  /** The largest serial Excel accepts as a date, 9999-12-31, in this system. */
  def maxSerial: BigDecimal = this match
    case DateSystem.Excel1900 => BigDecimal(2958465)
    case DateSystem.Excel1904 => BigDecimal(2957003)

object DateSystem:
  /** The system a `WorkbookMetadata.date1904` flag names. */
  def of(date1904: Boolean): DateSystem = if date1904 then Excel1904 else Excel1900
