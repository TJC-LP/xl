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
    out.record(35, Biff12Out.encode(_.int(0x0202)))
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
      val reader = new Reader
      Biff12.foldFrames(path, bytes, ())((_, r) => reader.consume(r)).map(_ => reader.result)
    }

  private final class Reader:
    private val types = mutable.ArrayBuffer.empty[String]
    private val variants = mutable.Map.empty[Int, ArrayMode.Dynamic]
    private val cells = mutable.ArrayBuffer.empty[Vector[(Int, Int)]]
    private var typesActive = false
    private var dynamicStore = false
    private var cellStore = false
    private var futureIndex = -1
    private var activeFuture = false
    private var extensionDepth = 0
    private var dynamicBegin = false

    def result: Map[Int, ArrayMode.Dynamic] =
      cells.iterator.zipWithIndex.flatMap { (entries, index) =>
        entries.iterator.collectFirst {
          case (t, v) if types.lift(t - 1).contains("XLDAPR") && variants.contains(v) =>
            index + 1 -> variants(v)
        }
      }.toMap

    def consume(r: Biff12.Record): XLResult[Unit] =
      r.kind match
        case 35 | 37 => extensionDepth += 1; Right(())
        case 36 | 38 => extensionDepth -= 1; Right(())
        case 4096 if extensionDepth == 1 && activeFuture =>
          // Excel also emits the implicit FRTBlank (no payload) on this start marker.
          if r.payloadSize == 0 || r.payloadSize >= 4 then { dynamicBegin = true; Right(()) }
          else Left(r.invalid("invalid dynamic-array property start record"))
        case 4097 if extensionDepth == 1 && activeFuture && dynamicBegin =>
          for
            flag <- r.byte(0)
            _ <- r.byte(1) // reserved fCollapsed is ignored on read
            _ <- Either.cond(flag == 0 || flag == 1, (), r.invalid("invalid fDynamic"))
          yield
            if flag == 1 then variants.update(futureIndex, ArrayMode.Dynamic())
            dynamicBegin = false
        case _ if extensionDepth != 0 => Right(())
        case 334 => typesActive = true; Right(())
        case 335 if typesActive => r.string(8, 255).map(s => { types += s; () })
        case 336 => typesActive = false; Right(())
        case 339 => r.string(4, 255).map { s => dynamicStore = s == "XLDAPR"; futureIndex = -1 }
        case 52 if dynamicStore => activeFuture = true; futureIndex += 1; Right(())
        case 53 => activeFuture = false; dynamicBegin = false; Right(())
        case 340 => dynamicStore = false; Right(())
        case 337 => r.int(4).map(flag => cellStore = flag == 1)
        case 51 if cellStore =>
          r.int(0).flatMap { n =>
            if n <= 0 || 4L + n.toLong * 8 != r.payloadSize then
              Left(r.invalid("invalid metadata directory size"))
            else
              (0 until n)
                .foldLeft[XLResult[Vector[(Int, Int)]]](Right(Vector.empty)) { (acc, i) =>
                  for
                    before <- acc
                    t <- r.int(4 + i * 8)
                    v <- r.int(8 + i * 8)
                  yield before :+ (t -> v)
                }
                .map(v => { cells += v; () })
          }
        case 338 => cellStore = false; Right(())
        case _ => Right(())
