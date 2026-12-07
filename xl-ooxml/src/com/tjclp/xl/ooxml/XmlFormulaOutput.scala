package com.tjclp.xl.ooxml

import com.tjclp.xl.cells.FormulaKind
import com.tjclp.xl.error.{XLError, XLException}

/** The low-level XML sinks have no return channel. Fail before emitting a synthetic formula. */
private[xl] object XmlFormulaOutput:
  val unsupported: XLError = XLError.UnsupportedCapability(
    "write XLSX",
    "binary formula with unmodeled tokens",
    "Preserve the source XLSB, or explicitly replace the formula with a value before exporting."
  )

  def attributes(kind: FormulaKind): List[(String, String)] = kind match
    case _: FormulaKind.OpaqueBinary => throw XLException(unsupported)
    case other => FormulaKindCodec.toAttrs(other)
