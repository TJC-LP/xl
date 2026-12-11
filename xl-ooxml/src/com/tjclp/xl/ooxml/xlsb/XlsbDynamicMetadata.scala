package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable

import com.tjclp.xl.cells.ArrayMode
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Dynamic-array anchor metadata (MS-XLSB §2.1.7.34). Cell indices are one-based and the value
 * inside the XLDAPR metadata store is zero-based.
 */
private[xl] object XlsbDynamicMetadata:
  val path = "xl/metadata.bin"
  val contentType = "application/vnd.ms-excel.sheetMetadata"

  /**
   * A new binary workbook has one XLDAPR cell metadata block shared by every spill anchor.
   * BrtEndDynamicArrayPr.fCollapsed is reserved and must be zero in XLSB.
   */
  // Excel's XLDAPR metadata uses its own FRT producer/version pair. Older XL writers
  // encoded these words as the single version 0x0202 under product zero.
  private[xlsb] def producer: Array[Byte] = Biff12Out.encode { out => out.short(2); out.short(2) }
  private def dynamicBlock(blocks: List[Biff12.Extension]): Boolean = blocks match
    case block :: Nil if block.kind == 35 =>
      block.targets.exists(t =>
        (t.product == 2 && t.version == 2) || (t.product == 0 && t.version == 0x0202)
      )
    case _ => false

  def part: Array[Byte] = Biff12Out.encode { out =>
    out.record(332)
    out.record(334, Biff12Out.encode(_.int(1)))
    out.record(
      335,
      Biff12Out.encode { p =>
        // MdtFlags: copy, pasteAll/Values, merge, splitFirst, row/col shift, clearFormats/Comments,
        // assign, coerce, cell metadata and the high reserved bit required by the binary format.
        p.int(0xd06ac0b0)
        p.int(120000)
        p.wideString("XLDAPR")
      }
    )
    out.record(336)
    out.record(339, Biff12Out.encode { p => p.int(1); p.wideString("XLDAPR") })
    out.record(52)
    out.record(35, producer)
    out.record(4096, Biff12Out.encode(_.int(0)))
    out.record(4097, Biff12Out.encode { p => p.byte(1); p.byte(0) })
    out.record(36)
    out.record(53)
    out.record(340)
    out.record(337, Biff12Out.encode { p => p.int(1); p.int(1) })
    out.record(51, Biff12Out.encode { p => p.int(1); p.int(1); p.int(0) })
    out.record(338)
    out.record(333)
  }

  def read(path: String, bytes: Array[Byte]): XLResult[Map[Int, ArrayMode.Dynamic]] =
    // Validate envelope nesting before inspecting the defined extension for XLDAPR.
    Biff12.fold(path, bytes, 332, 333, ())((_, _) => Right(())).flatMap { _ =>
      val decoder = new Decoder
      val types = mutable.Set.empty[Int]
      val variants = mutable.Set.empty[Int]
      val cells = mutable.ArrayBuffer.empty[(Int, Int, Int)]
      Biff12
        .foldWithContext(path, bytes, ()) { (_, r, blocks) =>
          decoder.consume(r, blocks, r.payloadSize).flatMap {
            case Event.DynamicType(t) => types += t; Right(())
            case Event.DynamicVariant(v) => variants += v; Right(())
            case Event.Cell(cm, n) =>
              (0 until n).foldLeft[XLResult[Unit]](Right(())) { (acc, i) =>
                for
                  _ <- acc
                  t <- r.int(4 + i * 8)
                  v <- r.int(8 + i * 8)
                yield
                  cells += ((cm, t, v))
                  ()
              }
            case Event.Ignore => Right(())
          }
        }
        .map { _ =>
          cells.iterator
            .collect[(Int, ArrayMode.Dynamic)] {
              case (cm, t, v) if types.contains(t) && variants.contains(v) =>
                cm -> ArrayMode.Dynamic()
            }
            .toMap
        }
    }

  /** Cell payloads are directories of (type, value) pairs read by the caller after validation. */
  enum Event derives CanEqual:
    case Ignore
    case DynamicType(index1: Int)
    case DynamicVariant(index0: Int)
    case Cell(cm: Int, records: Int)

  /**
   * Shared frame interpreter. For streaming reads only the fixed prefix is needed here, even if an
   * extension is enormous or a cell metadata block has many directory records. Positions are
   * assigned in encounter order, regardless of whether an entry ultimately describes an array.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  final class Decoder:
    private var typesActive = false
    private var dynamicStore = false
    private var cellStore = false
    private var typeCount = 0
    private var futureIndex = -1
    private var cellCount = 0
    private var activeFuture = false
    private var dynamicBegin = false

    def prefixLength(kind: Int): Int = kind match
      case 335 => 8 + 4 + 2 * 255
      case 339 => 4 + 4 + 2 * 255
      case 337 => 8
      case 51 => 4
      case 4097 => 2
      case _ => 0

    def consume(
      r: Biff12.Record,
      blocks: List[Biff12.Extension],
      fullSize: Int
    ): XLResult[Event] =
      // Preserve the complete-record decoder's distinction between oversized and truncated.
      def name(offset: Int): XLResult[String] =
        r.int(offset).flatMap { n =>
          if n > 255 && n <= (fullSize - offset - 4) / 2 then
            Left(XLError.SecurityError(s"${r.location} string length $n exceeds 255"))
          else r.string(offset, 255)
        }
      r.kind match
        case 4096 if dynamicBlock(blocks) && activeFuture =>
          // Excel also emits the implicit FRTBlank (no payload) on this start marker.
          if fullSize == 0 || fullSize >= 4 then { dynamicBegin = true; Right(Event.Ignore) }
          else Left(r.invalid("invalid dynamic-array property start record"))
        case 4097 if dynamicBlock(blocks) && activeFuture && dynamicBegin =>
          for
            flag <- r.byte(0)
            _ <- r.byte(1) // reserved fCollapsed is ignored on read
            _ <- Either.cond(flag == 0 || flag == 1, (), r.invalid("invalid fDynamic"))
          yield
            dynamicBegin = false
            if flag == 1 then Event.DynamicVariant(futureIndex) else Event.Ignore
        case _ if blocks.nonEmpty => Right(Event.Ignore)
        case 334 => typesActive = true; Right(Event.Ignore)
        case 335 if typesActive =>
          if typeCount == Int.MaxValue then Left(r.invalid("too many metadata types"))
          else
            name(8).map { s =>
              typeCount += 1
              if s == "XLDAPR" then Event.DynamicType(typeCount) else Event.Ignore
            }
        case 336 => typesActive = false; Right(Event.Ignore)
        case 339 =>
          name(4).map { s =>
            dynamicStore = s == "XLDAPR"
            futureIndex = -1
            Event.Ignore
          }
        case 52 if dynamicStore =>
          if futureIndex == Int.MaxValue then Left(r.invalid("too many future metadata blocks"))
          else
            activeFuture = true
            futureIndex += 1
            Right(Event.Ignore)
        case 53 => activeFuture = false; dynamicBegin = false; Right(Event.Ignore)
        case 340 => dynamicStore = false; Right(Event.Ignore)
        case 337 => r.int(4).map(flag => { cellStore = flag == 1; Event.Ignore })
        case 51 if cellStore =>
          r.int(0).flatMap { n =>
            if n <= 0 || 4L + n.toLong * 8 != fullSize then
              Left(r.invalid("invalid metadata directory size"))
            else if cellCount == Int.MaxValue then Left(r.invalid("too many cell metadata blocks"))
            else
              cellCount += 1
              Right(Event.Cell(cellCount, n))
          }
        case 338 => cellStore = false; Right(Event.Ignore)
        case _ => Right(Event.Ignore)
