package com.tjclp.xl.ooxml.xlsb

import scala.util.boundary, boundary.break
import scala.xml.{Elem, Node}
import com.tjclp.xl.cells.CellError
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Local declarations and optional cached data from a Dynamic Data Exchange external-link part. */
private[xl] final case class XlsbDdeLink(
  service: String,
  topic: String,
  items: Vector[XlsbDdeLink.Item]
):
  import XlsbDdeLink.*
  def xml: Elem =
    <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ddeLink ddeService={
      XmlUtil.escapeXstringAttr(service)
    } ddeTopic={XmlUtil.escapeXstringAttr(topic)}>{
      Option
        .when(items.nonEmpty)(<ddeItems>{
          items.map { i =>
            <ddeItem name={XmlUtil.escapeXstringAttr(i.name)} advise={
              if i.advise then "1" else "0"
            } preferPic={if i.picture then "1" else "0"} ole={if i.ole then "1" else "0"}>{
              i.values.map { v =>
                <values rows={v.rows.toString} cols={v.cols.toString}>{
                  v.cells.map { c =>
                    val (t, s) = c match
                      case Datum.Empty => ("nil", "")
                      case Datum.Number(n) => ("n", n.toString)
                      case Datum.Text(s) => ("str", XmlUtil.escapeXstring(s))
                      case Datum.Bool(b) => ("b", if b then "1" else "0")
                      case Datum.Error(e) => ("e", e.toExcel)
                    <value t={t}><val>{s}</val></value>
                  }
                }</values>
              }.toList
            }</ddeItem>
          }
        }</ddeItems>)
        .toList
    }</ddeLink></externalLink>

  def binary: Array[Byte] = Biff12Out.encode { out =>
    out.record(
      360,
      Biff12Out.encode(p => { p.short(1); p.wideString(service); p.wideString(topic) })
    )
    items.foreach { item =>
      out.record(577, Biff12Out.encode(_.wideString(item.name)))
      val flags = (if item.advise then 2 else 0) | (if item.picture then 4
                                                    else 0) | (if item.ole then 8 else 0)
      out.record(586, Biff12Out.encode(p => { p.short(flags); p.int(0); p.byte(1) }))
      item.values.foreach { data =>
        out.record(578, Biff12Out.encode(p => { p.int(data.rows); p.int(data.cols) }))
        data.cells.foreach {
          case Datum.Number(n) => out.record(580, Biff12Out.encode(_.double(n)))
          case Datum.Error(e) => out.record(581, Array(XlsbWriter.errorCodes(e).toByte))
          case Datum.Text(s) => out.record(582, Biff12Out.encode(_.wideString(s)))
          case Datum.Empty => out.record(583)
          case Datum.Bool(b) => out.record(584, Array((if b then 1 else 0).toByte))
        }
        out.record(579)
      }
      out.record(587)
    }
    out.record(588)
  }

private[xl] object XlsbDdeLink:
  enum Datum:
    case Empty
    case Number(value: Double)
    case Text(value: String)
    case Bool(value: Boolean)
    case Error(value: CellError)
  final case class Values(rows: Int, cols: Int, cells: Vector[Datum])
  final case class Item(
    name: String,
    advise: Boolean,
    picture: Boolean,
    ole: Boolean,
    values: Option[Values]
  )
  private def shape(rows: Int, cols: Int) =
    rows >= 1 && rows <= 1048576 && cols >= 1 && cols <= 16384
  private def checkedNumber(n: Double) =
    n.isFinite && (n == 0.0 || Math.abs(n) >= java.lang.Double.MIN_NORMAL)
  private def limit(s: String) = s.length <= 32767

  def fromXml(path: String, e: Elem): XLResult[XlsbDdeLink] = boundary:
    def bad(s: String): Nothing = break(Left(XLError.ParseError(path, s)))
    def attr(n: Node, k: String) = n.attribute(k).map(v => XmlUtil.decodeXstring(v.text))
    def string(n: Node, k: String) =
      attr(n, k).filter(limit).getOrElse(bad(s"missing or invalid DDE $k"))
    def bool(s: String): Boolean = s match
      case "1" | "true" => true
      case "0" | "false" => false
      case _ => bad("invalid DDE Boolean")
    def dim(n: Node, k: String) =
      attr(n, k).fold(1)(_.toIntOption.getOrElse(bad(s"invalid DDE $k")))
    def children(n: Node, allowed: Set[String]): Vector[Elem] =
      val es = n.child.collect { case x: Elem => x }.toVector
      es.find(x => !allowed(x.label)).foreach(x => bad(s"unsupported DDE element ${x.label}")); es
    def unique[A](v: Vector[A]): Option[A] =
      if v.size <= 1 then v.headOption else bad("duplicate DDE element")
    def checkAttrs(n: Node, allowed: Set[String]): Unit =
      n.attributes.asAttrMap.keys
        .find(k => !allowed(k))
        .foreach(k => bad(s"unsupported DDE attribute $k"))
    checkAttrs(e, Set("ddeService", "ddeTopic"))
    val service = string(e, "ddeService"); val topic = string(e, "ddeTopic")
    val items = unique(children(e, Set("ddeItems"))).toList.toVector.flatMap { wrapper =>
      checkAttrs(wrapper, Set.empty)
      children(wrapper, Set("ddeItem")).map { it =>
        checkAttrs(it, Set("name", "advise", "preferPic", "ole"))
        val name = string(it, "name");
        if name.isEmpty || name.length > 255 then bad("DDE item names require 1 to 255 characters")
        val ole = attr(it, "ole").exists(bool)
        if ole && name != "StdDocumentName" then bad("invalid OLE support item name")
        val values = unique(children(it, Set("values"))).map { v =>
          checkAttrs(v, Set("rows", "cols"))
          val r = dim(v, "rows"); val c = dim(v, "cols"); val all = children(v, Set("value"))
          if !shape(r, c) || r.toLong * c != all.size then
            bad("DDE cache dimensions do not match its values")
          Values(
            r,
            c,
            all.map { x =>
              checkAttrs(x, Set("t"));
              val field = unique(children(x, Set("val"))).getOrElse(bad("missing DDE value"));
              checkAttrs(field, Set.empty)
              val text = XmlUtil.decodeXstring(field.text)
              attr(x, "t").getOrElse("n") match
                case "nil" => Datum.Empty
                case "n" =>
                  Datum.Number(
                    text.toDoubleOption.filter(checkedNumber).getOrElse(bad("invalid DDE number"))
                  )
                case "b" => Datum.Bool(bool(text))
                case "str" if limit(text) => Datum.Text(text)
                case "e" =>
                  Datum.Error(
                    XlsbWriter.errorCodes.keys
                      .find(_.toExcel == text)
                      .getOrElse(bad("invalid DDE error"))
                  )
                case k => bad(s"invalid DDE data type $k")
            }
          )
        }
        Item(name, attr(it, "advise").exists(bool), attr(it, "preferPic").exists(bool), ole, values)
      }
    }
    Right(XlsbDdeLink(service, topic, items))

  final class Reader(service: String, topic: String):
    private val items = Vector.newBuilder[Item]
    private var name = ""
    private var flags = 0
    private var stage = 0
    private var rows = 0
    private var cols = 0
    private var values = Option.empty[Values]
    private var cells = Vector.empty[Datum]
    def accept(r: Biff12.Record): XLResult[Unit] =
      def size(n: Int) = Either.cond(r.payloadSize == n, (), r.invalid("invalid DDE record length"))
      def value(v: XLResult[Datum]): XLResult[Unit] =
        if cells.size >= rows.toLong * cols then Left(r.invalid("too many cached DDE values"))
        else v.map(d => cells :+= d)
      r.kind match
        case 577 if stage == 0 =>
          r.string(0, 255).flatMap { n =>
            Either.cond(
              n.nonEmpty && r.payloadSize == 4 + 2 * n.length, {
                name = n; stage = 1
              },
              r.invalid("invalid DDE item name")
            )
          }
        case 586 if stage == 1 =>
          for
            _ <- size(7); f <- r.byte(0);
            _ <- Either.cond(
              (f & 8) == 0 || name == "StdDocumentName",
              (),
              r.invalid("invalid OLE support item name")
            )
          yield { flags = f; stage = 2 }
        case 578 if stage == 2 =>
          for
            _ <- size(8)
            a <- r.int(0)
            b <- r.int(4)
            _ <- Either.cond(shape(a, b), (), r.invalid("invalid DDE cache dimensions"))
          yield { rows = a; cols = b; cells = Vector.empty; stage = 3 }
        case 580 if stage == 3 =>
          value(
            size(8)
              .flatMap(_ => r.double(0))
              .flatMap(n =>
                Either.cond(checkedNumber(n), Datum.Number(n), r.invalid("invalid DDE number"))
              )
          )
        case 581 if stage == 3 =>
          value(
            size(1)
              .flatMap(_ => r.byte(0))
              .flatMap(n =>
                XlsbWriter.errorCodes
                  .collectFirst { case (e, `n`) => Datum.Error(e) }
                  .toRight(r.invalid("invalid DDE error"))
              )
          )
        case 582 if stage == 3 => value(r.string(0, 32767).map(Datum.Text.apply))
        case 583 if stage == 3 => value(size(0).map(_ => Datum.Empty))
        case 584 if stage == 3 =>
          value(
            size(1)
              .flatMap(_ => r.byte(0))
              .flatMap(n =>
                Either.cond(n <= 1, Datum.Bool(n == 1), r.invalid("invalid DDE Boolean"))
              )
          )
        case 579 if stage == 3 =>
          Either.cond(
            cells.size == rows.toLong * cols && r.payloadSize == 0,
            { values = Some(Values(rows, cols, cells)); stage = 4 },
            r.invalid("incomplete DDE cache")
          )
        case 587 if stage == 2 || stage == 4 =>
          size(0).map { _ =>
            items += Item(name, (flags & 2) != 0, (flags & 4) != 0, (flags & 8) != 0, values);
            values = None; cells = Vector.empty; stage = 0
          }
        case 588 if stage == 0 => size(0)
        case k => Left(r.invalid(s"unexpected DDE record $k"))
    def result: XlsbDdeLink = XlsbDdeLink(service, topic, items.result())

  def start(r: Biff12.Record): XLResult[Reader] = for
    service <- r.string(2, 32767); at = 6 + 2 * service.length; topic <- r.string(at, 32767)
    _ <- Either.cond(
      r.payloadSize == at + 4 + 2 * topic.length,
      (),
      r.invalid("invalid DDE service or topic")
    )
  yield new Reader(service, topic)
