package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Add an XLDAPR directory entry to a real binary metadata part without changing any existing type,
 * future-block or cell-metadata index.
 */
private[xl] object XlsbMetadataAppend:
  def dynamic(path: String, raw: Array[Byte]): XLResult[(Array[Byte], Int)] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val existing = ok(XlsbDynamicMetadata.read(path, raw))
    existing.keysIterator.minOption.foreach(i => break(Right(raw -> i)))
    var types = Option.empty[Biff12.Record]; var typeEnd = 0; var typeCount = 0; var typeId = 0
    var futures = Option.empty[Biff12.Record]; var futureEnd = 0; var futureCount = 0;
    var xldap = false
    var cell = Option.empty[Biff12.Record]; var cellEnd = 0; var cellCount = 0;
    var cellStore = false
    var beforeDirs = Int.MaxValue; var afterBegin = 0; var end = 0
    ok(Biff12.fold(path, raw, 332, 333, ()) { (_, r) =>
      r.kind match
        case 332 => afterBegin = r.endOffset
        case 334 => types = Some(r)
        case 335 => typeCount += 1; if ok(r.string(8, 255)) == "XLDAPR" then typeId = typeCount
        case 336 => typeEnd = r.frameOffset
        case 339 => xldap = ok(r.string(4, 255)) == "XLDAPR"; if xldap then futures = Some(r)
        case 52 if xldap => futureCount += 1
        case 340 if xldap => futureEnd = r.frameOffset; xldap = false
        case 337 =>
          beforeDirs = beforeDirs.min(r.frameOffset); cellStore = ok(r.int(4)) == 1
          if cellStore then cell = Some(r)
        case 51 if cellStore => cellCount += 1
        case 338 if cellStore => cellEnd = r.frameOffset; cellStore = false
        case _ => ()
      Right(())
    })
    ok(Biff12.foldFrames(path, raw, ()) { (_, r) =>
      if r.kind == 333 then end = r.frameOffset; Right(())
    })
    val changes = mutable.ArrayBuffer.empty[XlsbRecordEdits.Replacement]
    def frame(kind: Int, f: Biff12Out => Unit) =
      Biff12Out.encode(_.record(kind, Biff12Out.encode(f)))
    def push(at: Int, b: Array[Byte]) = changes += XlsbRecordEdits.Replacement(at, at, b)
    def count(h: Biff12.Record, n: Int): Unit =
      val bytes = h.payloadBytes; ok(h.int(0));
      ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN).putInt(0, n)
      changes += XlsbRecordEdits.Replacement(
        h.frameOffset,
        h.endOffset,
        Biff12Out.encode(_.record(h.kind, bytes))
      )
    if typeId == 0 then
      val one = frame(335, p => { p.int(0xd06ac0b0); p.int(120000); p.wideString("XLDAPR") })
      typeId = typeCount + 1
      types match
        case Some(t) =>
          if typeEnd == 0 then break(Left(t.invalid("incomplete metadata types")));
          count(t, typeId); push(typeEnd, one)
        case None => push(afterBegin, frame(334, _.int(1)) ++ one ++ frame(336, _ => ()))
    val item = Biff12Out.encode { out =>
      out.record(52); out.record(35, Biff12Out.encode(_.int(0x0202)));
      out.record(4096, Biff12Out.encode(_.int(0)))
      out.record(4097, Array[Byte](1, 0)); out.record(36); out.record(53)
    }
    futures match
      case Some(f) =>
        if futureEnd == 0 then break(Left(f.invalid("incomplete future metadata")));
        count(f, futureCount + 1); push(futureEnd, item)
      case None =>
        push(
          beforeDirs.min(end),
          frame(339, p => { p.int(1); p.wideString("XLDAPR") }) ++ item ++ frame(340, _ => ())
        )
    val directory = frame(51, p => { p.int(1); p.int(typeId); p.int(futureCount) })
    cell match
      case Some(c) =>
        if cellEnd == 0 then break(Left(c.invalid("incomplete cell metadata")));
        count(c, cellCount + 1); push(cellEnd, directory)
      case None =>
        push(
          beforeDirs.min(end),
          frame(337, p => { p.int(1); p.int(1) }) ++ directory ++ frame(338, _ => ())
        )
    val updated = XlsbRecordEdits.replace(raw, changes.toVector.sortBy(c => (c.from, c.until)))
    Right(updated -> (cellCount + 1))
