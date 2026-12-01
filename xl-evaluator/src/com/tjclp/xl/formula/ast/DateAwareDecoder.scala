package com.tjclp.xl.formula.ast

import com.tjclp.xl.cells.{Cell, DateSystem}
import com.tjclp.xl.codec.CodecError

/**
 * #970: a reference decoder whose answer depends on the workbook's date system (a date cell's
 * serial, a serial's date). The AST holds it as a plain `Cell => Either[CodecError, A]`, which
 * reads in the 1900 system; the evaluator, which knows the workbook, decodes through [[in]] with
 * the book's system instead.
 */
final class DateAwareDecoder[A](run: (Cell, DateSystem) => Either[CodecError, A])
    extends (Cell => Either[CodecError, A]):

  def apply(cell: Cell): Either[CodecError, A] = run(cell, DateSystem.Excel1900)

  /** This decoder in the date system `system`. */
  def in(system: DateSystem): Cell => Either[CodecError, A] = cell => run(cell, system)

object DateAwareDecoder:
  /** `decode` in `system` when it is date-aware; any other decoder as it is. */
  def in[A](
    decode: Cell => Either[CodecError, A],
    system: DateSystem
  ): Cell => Either[CodecError, A] =
    decode match
      case aware: DateAwareDecoder[A @unchecked] => aware.in(system)
      case other => other
