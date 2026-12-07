package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult

/**
 * Relocate the framed formula of each BrtName without reserializing its flags, strings or macro
 * attributes. Workbook names have no cell anchor; relative name tokens use the model's A1 origin.
 */
private[xl] object XlsbAxisNames:
  def apply(
    path: String,
    source: Array[Byte],
    book: XlsbParts.Book,
    edit: XlsbFormulaGridEdit.Edit,
    context: Int => XlsbFormula.Context,
    unaffected: Set[Int]
  ): XLResult[Array[Byte]] = boundary:
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val writes = Vector.newBuilder[XlsbRecordEdits.Replacement]
    val origin = ARef.from0(0, 0)
    get(Biff12.fold(path, source, 131, 132, ()) { (_, r) =>
      if r.kind == 39 then
        val owner = get(r.int(5)); val name = get(r.string(9, 255));
        val start = 13 + name.length * 2
        val n = get(r.int(start))
        if n < 0 || n > XlsbFormula.maxTokens then
          break(Left(r.invalid("invalid name formula length")))
        val extraAt = start + 4 + n; val length = get(r.int(extraAt))
        if length < 0 || length > r.payloadSize - extraAt - 4 then
          break(Left(r.invalid("invalid name formula ancillary length")))
        val end = extraAt + 4 + length
        if n > 0 then
          val fields = r.payloadBytes; val raw = Arrays.copyOfRange(fields, start, end)
          val sheet = book.tabs.lift(owner).fold("")(_.name.value)
          val updated = get(
            XlsbFormulaGridEdit.rewrite(
              raw,
              origin,
              origin,
              sheet,
              edit,
              context(owner),
              shared = true,
              unaffectedXtis = unaffected
            )
          )
          if !Arrays.equals(updated, raw) then
            writes += XlsbRecordEdits.Replacement(
              r.frameOffset,
              r.endOffset,
              Biff12Out.encode(_.record(39, fields.take(start) ++ updated ++ fields.drop(end)))
            )
      Right(())
    })
    val changes = writes.result()
    Right(if changes.isEmpty then source else XlsbRecordEdits.replace(source, changes))
