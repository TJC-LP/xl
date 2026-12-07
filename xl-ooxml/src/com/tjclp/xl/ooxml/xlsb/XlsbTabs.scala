package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary, boundary.break
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.SheetRef

/**
 * Reorder/rename BrtBundleSh records by original identity. XTI slots keep their IDs so unaffected
 * formula tokens, charts, sheet links and external references keep their targets.
 */
private[xl] object XlsbTabs:
  final case class Slot(source: Option[Int], ref: SheetRef)

  def blankWorksheet: Array[Byte] = Biff12Out.encode { out =>
    out.record(129); out.record(148, Array.fill[Byte](16)(0)); out.record(145); out.record(146);
    out.record(130)
  }

  def rewrite(
    path: String,
    bytes: Array[Byte],
    source: XlsbParts.Book,
    slots: Vector[Slot],
    active: Int,
    ensureSelf: Boolean
  ): XLResult[Array[Byte]] = boundary:
    import XlsbRecordEdits.Replacement
    def get[A](r: XLResult[A]) = r.fold(e => break(Left(e)), identity)
    val edits = Vector.newBuilder[Replacement]
    val sourceToOutput = slots.zipWithIndex.collect { case (Slot(Some(i), _), out) =>
      i -> out
    }.toMap
    val selfId = source.tables.suppliers.indexOf(XlsbFormulaTables.Supplier.Self)
    val supplier = if selfId < 0 then source.tables.suppliers.size else selfId
    val covered = source.tables.xtis.collect {
      case x if x.supplier == supplier && x.first == x.last =>
        sourceToOutput.getOrElse(x.first, -1)
    }.toSet
    val newXtis = if ensureSelf then slots.indices.filterNot(covered).toVector else Vector.empty
    var xtiPresent = false
    var afterDirectory = 0
    var begin = -1
    var end = -1
    val bundles = Vector.newBuilder[Biff12.Record]
    var inside = false
    val views = Vector.newBuilder[Biff12.Record]

    def change(r: Biff12.Record, payload: Array[Byte]): Unit =
      edits += Replacement(r.frameOffset, r.endOffset, Biff12Out.encode(_.record(r.kind, payload)))

    get(Biff12.fold(path, bytes, 131, 132, ()) { (_, r) =>
      r.kind match
        case 143 => begin = r.endOffset; inside = true
        case 144 => end = r.frameOffset; afterDirectory = r.endOffset; inside = false
        case 666 => afterDirectory = r.endOffset
        case 156 if inside => bundles += r
        case 158 => views += r
        case 362 =>
          xtiPresent = true
          val count = get(r.int(0))
          val payload = r.payloadBytes
          val out = ByteBuffer.wrap(payload).order(ByteOrder.LITTLE_ENDIAN)
          if count < 0 || count.toLong * 12 + 4 != r.payloadSize then
            break(Left(r.invalid("invalid XTI count")))
          (0 until count).foreach { i =>
            val at = 4 + i * 12
            val supplier = get(r.int(at))
            if source.tables.suppliers.lift(supplier).contains(XlsbFormulaTables.Supplier.Self) then
              val first = get(r.int(at + 4)); val last = get(r.int(at + 8))
              val f = if first < 0 then first else sourceToOutput.getOrElse(first, -1)
              val l = if last < 0 then last else sourceToOutput.getOrElse(last, -1)
              if f == -1 || l == -1 then { out.putInt(at + 4, -1); out.putInt(at + 8, -1) }
              else { out.putInt(at + 4, f.min(l)); out.putInt(at + 8, f.max(l)) }
          }
          if newXtis.nonEmpty then
            val combined = Biff12Out.encode { p =>
              p.int(count + newXtis.size); p.bytes(payload.drop(4))
              newXtis.foreach(i => { p.int(supplier); p.int(i); p.int(i) })
            }
            val records = Biff12Out.encode { p =>
              if selfId < 0 then p.record(357)
              p.record(362, combined)
            }
            edits += Replacement(r.frameOffset, r.endOffset, records)
          else if !java.util.Arrays.equals(payload, r.payloadBytes) then change(r, payload)
        case 39 =>
          val scope = get(r.int(5))
          if scope >= 0 then
            sourceToOutput.get(scope) match
              case Some(out) if out != scope =>
                val payload = r.payloadBytes;
                ByteBuffer.wrap(payload).order(ByteOrder.LITTLE_ENDIAN).putInt(5, out);
                change(r, payload)
              case None =>
                break(
                  Left(
                    XLError.UnsupportedCapability(
                      "delete XLSB sheet",
                      "re-indexing defined names",
                      "the removed sheet owns a local defined name"
                    )
                  )
                )
              case _ => ()
        case _ => ()
      Right(())
    })
    val records = bundles.result()
    if begin < 0 || end < begin || records.size != source.tabs.size then
      break(Left(XLError.ParseError(path, "missing or inconsistent sheet directory")))
    if !xtiPresent && newXtis.nonEmpty then
      val externals = Biff12Out.encode { out =>
        out.record(353); out.record(357)
        out.record(
          362,
          Biff12Out.encode { p =>
            p.int(newXtis.size); newXtis.foreach(i => { p.int(0); p.int(i); p.int(i) })
          }
        )
        out.record(354)
      }
      edits += Replacement(afterDirectory, afterDirectory, externals)
    val segment = Biff12Out.encode { out =>
      slots.foreach { slot =>
        val ref = slot.ref
        val raw = slot.source.flatMap(records.lift)
        raw.foreach { r =>
          val i = slot.source.fold(0)(identity)
          val previous = records.lift(i - 1).fold(begin)(_.endOffset)
          out.bytes(java.util.Arrays.copyOfRange(bytes, previous, r.frameOffset))
        }
        if slot.source
            .flatMap(source.tabs.lift)
            .exists(t =>
              t.name == ref.name && t.visibility == ref.state && t.sheetId == ref.sheetId && t.relId == ref.relationshipId
            )
        then
          raw.foreach(r =>
            out.bytes(java.util.Arrays.copyOfRange(bytes, r.frameOffset, r.endOffset))
          )
        else
          val state = ref.state.getOrElse("visible") match
            case "visible" => 0
            case "hidden" => 1
            case "veryHidden" => 2
            case s => break(Left(XLError.InvalidWorkbook(s"unknown visibility $s")))
          val tab = Biff12Out.encode { p =>
            p.int(state)
            if source.legacyBeta2 then p.int(raw.fold(0)(r => get(r.int(4))))
            p.int(ref.sheetId)
            if ref.relationshipId.isEmpty then p.int(-1) else p.wideString(ref.relationshipId)
            p.wideString(ref.name.value)
          }
          out.record(156, tab)
      }
      val last = records.lastOption.fold(begin)(_.endOffset)
      out.bytes(java.util.Arrays.copyOfRange(bytes, last, end))
    }
    edits += Replacement(begin, end, segment)
    views.result().zipWithIndex.foreach { (r, i) =>
      val oldFirst = get(r.int(20)); val oldActive = get(r.int(24))
      val newFirst = sourceToOutput.getOrElse(oldFirst, 0)
      val newActive = if i == 0 then active else sourceToOutput.getOrElse(oldActive, active)
      if newFirst != oldFirst || newActive != oldActive then
        val payload = r.payloadBytes
        val out = ByteBuffer.wrap(payload).order(ByteOrder.LITTLE_ENDIAN)
        out.putInt(20, newFirst); out.putInt(24, newActive)
        change(r, payload)
    }
    Right(XlsbRecordEdits.replace(bytes, edits.result().sortBy(_.from)))
