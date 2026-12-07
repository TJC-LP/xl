package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.UUID
import scala.util.Try
import scala.xml.{Elem, NamespaceBinding, PrefixedAttribute}
import com.tjclp.xl.error.{XLError, XLResult}

/** An ACUID prefix identifies its following style or note in SpreadsheetML revision metadata. */
private[xlsb] object XlsbStyleUids:
  val ns = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
  val revision16 = "http://schemas.microsoft.com/office/spreadsheetml/2017/revision16"
  private val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"

  def withRevision16(e: Elem, uid: String, root: Boolean = false): Elem =
    val tagged = e.copy(
      scope = NamespaceBinding("xr16", revision16, e.scope),
      attributes = PrefixedAttribute("xr16", "uid", uid, e.attributes)
    )
    if root then
      tagged.copy(
        scope = NamespaceBinding("mc", mc, tagged.scope),
        attributes = PrefixedAttribute("mc", "Ignorable", "xr16", tagged.attributes)
      )
    else tagged

  /** Match by namespace so a producer may choose its own prefix for revision metadata. */
  def revision16Keys(e: Elem): Set[String] = e.attributes.asAttrMap.collect {
    case (key, _)
        if key.endsWith(":uid") && e.scope.getURI(key.takeWhile(_ != ':')) == revision16 =>
      key
    case (key, value)
        if key.endsWith(":Ignorable") && e.scope.getURI(key.takeWhile(_ != ':')) == mc &&
          value.trim.split("\\s+").forall(prefix => e.scope.getURI(prefix) == revision16) =>
      key
  }.toSet

  final case class Uid(start: Int, text: String)

  def read(path: String, b: Array[Byte], owner: Int = 48): XLResult[Map[Int, Uid]] =
    final case class State(
      blocks: List[Biff12.Extension] = Nil,
      uid: Option[Uid] = None,
      closed: Boolean = false,
      found: Map[Int, Uid] = Map.empty
    )
    Biff12
      .foldFrames(path, b, State()) { (s, r) =>
        r.kind match
          case 35 | 37 =>
            Biff12.readExtension(r).map(b => State(blocks = b :: s.blocks, found = s.found))
          case 3072 if Biff12.excelBlock(s.blocks, 37) && r.payloadSize == 16 =>
            text(r).map(id => s.copy(uid = s.blocks.headOption.map(block => Uid(block.offset, id))))
          case 36 | 38 =>
            s.blocks match
              case b :: rest if b.kind + 1 == r.kind =>
                Right(s.copy(blocks = rest, closed = s.uid.nonEmpty && rest.isEmpty))
              case _ => Left(r.invalid("unexpected revision metadata envelope end"))
          case kind if kind == owner && s.closed =>
            Right(State(found = s.found ++ s.uid.map(r.frameOffset -> _).toList))
          case _ => Right(State(blocks = s.blocks, found = s.found))
      }
      .map(_.found)

  /** ACUID is also used to identify external connections. */
  def text(r: Biff12.Record): XLResult[String] =
    if r.payloadSize != 16 then Left(r.invalid("invalid revision UID length"))
    else
      val a = ByteBuffer.wrap(r.payloadBytes).order(ByteOrder.LITTLE_ENDIAN)
      val hi =
        ((a.getInt(0).toLong & 0xffffffffL) << 32) | ((a.getShort(4).toLong & 65535) << 16) | (a
          .getShort(6)
          .toLong & 65535)
      val lo = a.order(ByteOrder.BIG_ENDIAN).getLong(8)
      Right("{" + new UUID(hi, lo).toString.toUpperCase(java.util.Locale.ROOT) + "}")

  def attach(e: Elem, uid: Option[Uid]): Elem = uid.fold(e) { u =>
    e.copy(
      scope = new NamespaceBinding("xr", ns, e.scope),
      attributes = new PrefixedAttribute("xr", "uid", u.text, e.attributes)
    )
  }

  def prefix(e: Elem): XLResult[Array[Byte]] = prefixValue(e.attribute(ns, "uid").map(_.text))

  def prefixValue(value: Option[String]): XLResult[Array[Byte]] = prefixValue(value, 0x1000)

  def prefixValue(value: Option[String], version: Int): XLResult[Array[Byte]] = value match
    case None => Right(Array.emptyByteArray)
    case Some(v) =>
      Try(UUID.fromString(v.stripPrefix("{").stripSuffix("}"))).toOption
        .toRight(XLError.InvalidWorkbook("invalid revision UID"))
        .map { u =>
          val a = ByteBuffer.allocate(16).order(ByteOrder.LITTLE_ENDIAN)
          val hi = u.getMostSignificantBits
          a.putInt((hi >>> 32).toInt); a.putShort((hi >>> 16).toShort); a.putShort(hi.toShort)
          a.order(ByteOrder.BIG_ENDIAN).putLong(u.getLeastSignificantBits)
          Biff12Out.encode { p =>
            p.record(37, Biff12Out.encode { o => o.short(1); o.short(version); o.short(0x8000) })
            p.record(3072, a.array()); p.record(38)
          }
        }
