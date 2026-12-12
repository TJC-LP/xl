package com.tjclp.xl.ooxml

import com.tjclp.xl.error.XLError

/**
 * A checked XML serialization rejects native expressions that have no SpreadsheetML representation.
 */
private[xl] object XmlFormulaOutput:
  val unsupported: XLError = XLError.UnsupportedCapability(
    "write XLSX",
    "binary formula with unmodeled tokens",
    "Preserve the source XLSB, or explicitly replace the formula with a value before exporting."
  )
  def checkedAttributes(
    kind: com.tjclp.xl.cells.FormulaKind
  ): com.tjclp.xl.error.XLResult[List[(String, String)]] = kind match
    case _: com.tjclp.xl.cells.FormulaKind.OpaqueBinary => Left(unsupported)
    case other => Right(FormulaKindCodec.toAttrs(other))
