package com.tjclp.xl.io.streaming

import java.io.{BufferedOutputStream, DataOutputStream, InputStream, OutputStream, RandomAccessFile}
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.{Files, Path}
import scala.collection.mutable
import scala.util.Using
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.XlsbImport
import com.tjclp.xl.ooxml.{ContentTypes, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

/**
 * Reconcile the SST header, compacting orphaned strings across all source grids and revisions when
 * the new reference count would fall below the original unique count. Liveness and ordinal
 * remapping live in spill files; the worksheet and SST payloads are streamed verbatim.
 */
private[io] object XlsbStreamSst:
  private def ok[A](r: XLResult[A]): A = r.fold(e => throw XLException(e), identity)
  private def fail(path: String, msg: String): Nothing = throw XLException(
    XLError.ParseError(path, msg)
  )
  private def le(bytes: Array[Byte]) = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)

  def reconcile(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    replaced: Map[String, Path],
    removed: Int,
    config: ReaderConfig,
    spill: () => Path
  ): Map[String, Path] =
    if removed == 0 then return Map.empty
    val ref = c.rels
      .findByType(XmlUtil.relTypeSharedStrings)
      .getOrElse(fail(c.main, "missing SST relationship"))
    val part = ok(pkg.target(c.main, ref))
    def input(p: String) = replaced.get(p).fold(ok(pkg.openPart(p)))(Files.newInputStream(_))
    val (total, unique) = Using.resource(input(part)) { in =>
      boundary[(Int, Int)] {
        new XlsbRawRecords(part, in, config).foreach { r =>
          if r.start != 0 || r.kind != 159 || r.size != 8 then fail(part, "invalid SST header")
          val b = le(r.data()); break((b.getInt(0), b.getInt(4)))
        }
        fail(part, "empty SST")
      }
    }
    val left = total - removed
    if total < removed || unique < 0 then fail(part, "negative SST count after edits")
    val table = spill()
    def rewriteTable(kept: Int, keep: Int => Boolean): Unit =
      Using.resource(new BufferedOutputStream(Files.newOutputStream(table))) { out =>
        Using.resource(input(part)) { in =>
          var i = 0; var ended = false
          new XlsbRawRecords(part, in, config).foreach { r =>
            if ended then fail(part, "bytes after SST end")
            if r.semantic && r.kind == 159 then
              val b = r.data(); le(b).putInt(0, left).putInt(4, kept); r.writeHeader(out);
              out.write(b)
            else if r.semantic && r.kind == 19 then
              if keep(i) then r.copy(out) else r.skip()
              i += 1
            else { r.copy(out); if r.semantic && r.kind == 160 then ended = true }
          }
          if i != unique || !ended then fail(part, "invalid SST item count")
        }
      }
    if left >= unique then { rewriteTable(unique, _ => true); Map(part -> table) }
    else
      val manifest = ok(
        ContentTypes
          .fromXml(ok(pkg.xmlPart("[Content_Types].xml")))
          .left
          .map(XLError.ParseError("[Content_Types].xml", _))
      )
      val revisions = manifest.overrides.collect {
        case (p, t) if t.equalsIgnoreCase("application/vnd.ms-excel.revisionLog") =>
          p.stripPrefix("/") -> true
      }.toVector
      val consumers = (c.tabs
        .filter(t => t.kind.isEmpty || t.kind.exists(_.isMacro))
        .flatMap(_.path.map(_ -> false)) ++ revisions).distinct
      val flags = spill(); val ordinals = spill()
      Using.resource(new RandomAccessFile(flags.toFile, "rw")) { active =>
        active.setLength((unique.toLong + 7) / 8)
        var live = 0
        def visit(p: String, revision: Boolean, output: Option[OutputStream])(
          map: Int => Int
        ): Boolean =
          Using.resource(input(p)) { in =>
            var grid = revision; var changed = false
            new XlsbRawRecords(p, in, config).foreach { r =>
              if r.semantic && r.kind == 145 then grid = true
              if r.semantic && r.kind == 146 then grid = false
              if r.semantic && grid && (r.kind == 7 || r.kind == 18) then
                val at = if r.kind == 18 then 4 else 8
                val header = r.prefix(at + 4); val b = le(header); val old = b.getInt(at)
                if old < 0 || old >= unique then fail(p, s"invalid shared string $old")
                val next = map(old); changed ||= next != old
                output match
                  case Some(out) =>
                    b.putInt(at, next); r.writeHeader(out); out.write(header); r.rest(out)
                  case None => r.skip()
              else output.fold(r.skip())(r.copy)
            }
            changed
          }
        consumers.foreach { (p, rev) =>
          visit(p, rev, None) { i =>
            val at = i >>> 3; val bit = 1 << (i & 7)
            active.seek(at); val flags = active.readUnsignedByte()
            if (flags & bit) == 0 then { active.seek(at); active.writeByte(flags | bit); live += 1 }
            i
          }
        }
        if live > left then fail(part, "SST reference count below live item count")
        Using.resource(
          new DataOutputStream(new BufferedOutputStream(Files.newOutputStream(ordinals)))
        ) { out =>
          active.seek(0); var flags = 0; var n = 0
          (0 until unique).foreach { i =>
            if (i & 7) == 0 then flags = active.readUnsignedByte()
            if (flags & (1 << (i & 7))) != 0 then { out.writeInt(n); n += 1 }
            else out.writeInt(-1)
          }
        }
        Using.resource(new RandomAccessFile(ordinals.toFile, "r")) { ids =>
          ids.seek(0); rewriteTable(live, _ => ids.readInt() >= 0)
          consumers
            .flatMap { (p, rev) =>
              val next = spill()
              val changed = Using.resource(new BufferedOutputStream(Files.newOutputStream(next))) {
                out =>
                  visit(p, rev, Some(out)) { i =>
                    ids.seek(i.toLong * 4); val mapped = ids.readInt();
                    if mapped < 0 then fail(p, "missing live SST entry"); mapped
                  }
              }
              Option.when(changed)(p -> next)
            }
            .toMap
            .updated(part, table)
        }
      }
