package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Arrays
import scala.util.boundary, boundary.break
import com.tjclp.xl.error.{XLError, XLResult}

/** Remove BrtName slots and adjust the one-based name operands in source formulas. */
private[xl] final class XlsbRemovedNames(count: Int, removed: Set[Int], localXtis: Set[Int]):
  import XlsbRecordEdits.Replacement
  private val indices = (1 to count).iterator
    .filterNot(removed)
    .zipWithIndex
    .collect {
      case (old, index) if old != index + 1 => old -> Some(index + 1)
    }
    .toMap ++ removed.map(_ -> None)

  /** A token scan is unnecessary when none of its possible name operands are present. */
  private def couldRefer(bytes: Array[Byte]): Boolean =
    val b = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)
    @scala.annotation.tailrec
    def scan(i: Int): Boolean =
      if i > bytes.length - 5 then false
      else
        val tag = bytes(i) & 255
        val local = (tag == 0x23 || tag == 0x43 || tag == 0x63) && indices.contains(b.getInt(i + 1))
        val qualified = i <= bytes.length - 7 && (tag == 0x39 || tag == 0x59 || tag == 0x79) &&
          localXtis(b.getShort(i + 1) & 0xffff) && indices.contains(b.getInt(i + 3))
        local || qualified || scan(i + 1)
    scan(0)

  def rewrite(
    path: String,
    bytes: Array[Byte],
    workbook: Boolean,
    grid: Boolean,
    table: Boolean,
    inspectUnmodeled: Boolean
  ): XLResult[Array[Byte]] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val changes = Vector.newBuilder[Replacement]
    val uids =
      if workbook then ok(XlsbStyleUids.read(path, bytes, owner = 39))
      else Map.empty[Int, XlsbStyleUids.Uid]
    ok(Biff12.foldWithContext(path, bytes, 0) { (previousId, r, blocks) =>
      val ordinary = blocks.isEmpty
      val nameId = if workbook && ordinary && r.kind == 39 then previousId + 1 else previousId
      if workbook && ordinary && r.kind == 39 && removed(nameId) then
        changes += Replacement(
          uids.get(r.frameOffset).fold(r.frameOffset)(_.start),
          r.endOffset,
          Array.emptyByteArray
        )
      else
        val fields = Vector.newBuilder[Replacement]
        def remap(formula: Array[Byte]): Option[Array[Byte]] =
          if !couldRefer(formula) then None
          else
            val next = ok(XlsbFormulaReindex.rewrite(formula, indices, localNameXtis = localXtis))
            Option.unless(Arrays.equals(formula, next))(next)
        def parsed(at: Int, countAt: Option[Int] = None): Int =
          val (raw, end) = ok(XlsbRuleFields.formula(r, at))
          raw.flatMap(remap).foreach { next =>
            fields += Replacement(at, end, next)
            countAt.foreach(off => fields += Replacement(off, off + 4, next.take(4)))
          }
          end
        if XlsbFutureHeaders.hasHeader(r, blocks) then
          if (ok(r.int(0)) & 4) != 0 then
            ok(XlsbFRTHeader.read(r)).formulas.foreach { field =>
              remap(field.parsed.toArray).foreach(next =>
                fields += Replacement(field.from, field.until, ok(XlsbFRTHeader.formula(next)))
              )
            }
        else if ordinary then
          r.kind match
            case 39 if workbook => parsed(13 + 2 * ok(r.string(9, 255)).length)
            case n if grid && n >= 8 && n <= 11 => parsed(ok(XlsbSourceGroups.formulaStart(r)))
            case 426 if grid => parsed(17)
            case 427 if grid => parsed(16)
            case 351 | 352 if table => parsed(1)
            case 463 if grid =>
              val first = ok(XlsbRuleFields.nullable(r, 42, 32767))._2
              Vector(30, 34, 38).foldLeft(first) { (at, off) =>
                if ok(r.int(off)) > 0 then parsed(at, Some(off)) else at
              }
            case 471 if grid && ok(r.int(20)) > 0 => parsed(24, Some(20))
            case 64 if grid =>
              val first = ok(XlsbRuleFields.sqref(r, 4))._2
              val at = Vector(32, 225, 32, 255).foldLeft(first)((pos, max) =>
                ok(XlsbRuleFields.nullable(r, pos, max))._2
              )
              parsed(parsed(at))
            case _ if inspectUnmodeled && couldRefer(r.payloadBytes) =>
              break(
                Left(
                  XLError.UnsupportedCapability(
                    "remove XLSB defined name",
                    r.location,
                    "This source record may use an affected name ordinal in an unmodeled formula."
                  )
                )
              )
            case _ => ()
        val patches = fields.result()
        if patches.nonEmpty then
          val payload = XlsbRecordEdits.replace(r.payloadBytes, patches.sortBy(_.from))
          changes += Replacement(
            r.frameOffset,
            r.endOffset,
            Biff12Out.encode(_.record(r.kind, payload))
          )
      Right(nameId)
    })
    val updates = changes.result()
    Right(if updates.isEmpty then bytes else XlsbRecordEdits.replace(bytes, updates))
