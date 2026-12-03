package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, PrefixedAttribute}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/**
 * MS-XLSB §2.1.7.22 external connections. Query text and endpoint properties are data and are never
 * executed. An unfamiliar provider/parameter extension refuses translation of the part.
 */
private[xl] object XlsbConnections:
  private val revision = XlsbStyleUids.revision16
  private val common = Vector(
    "keepAlive",
    "new",
    "deleted",
    "onlyUseConnectionFile",
    "background",
    "refreshOnLoad",
    "saveData"
  )
  private val strings = Vector("sourceFile", "odcFile", "description", "name", "singleSignOnId")
  private val credentials = Vector("integrated", "none", "stored", "prompt")
  private val web = Vector(
    "xml",
    "sourceData",
    "parsePre",
    "consecutive",
    "firstRow",
    "xl97",
    "textDates",
    "xl2000",
    "htmlTables"
  )
  private val html = Vector("none", "rtf", "all")
  private val olap = Vector(
    "local",
    "localRefresh",
    "serverFill",
    "serverFontColor",
    "serverFont",
    "serverNumberFormat",
    "sendLocale"
  )
  private val connAttrs = (common ++ strings ++ Vector(
    "id",
    "type",
    "reconnectionMethod",
    "refreshedVersion",
    "minRefreshableVersion",
    "savePassword",
    "interval",
    "credentials"
  )).toSet
  private def node(label: String, a: Seq[(String, String)], children: Seq[Elem] = Seq.empty) =
    XmlUtil.elem(label, a*)(children*)
  private def fail(p: String, msg: String) = XLError.ParseError(p, msg)
  private def flag(mask: Int, names: Vector[String]) =
    names.indices.map(i => names(i) -> (if (mask & (1 << i)) == 0 then "0" else "1"))
  private def attrs(e: Elem) = e.attributes.asAttrMap
  private def expect(e: Elem, names: Set[String], p: String): XLResult[Unit] =
    val extra = attrs(e).keySet -- names
    Either.cond(
      extra.isEmpty,
      (),
      fail(p, s"unsupported ${e.label} attributes: ${extra.toVector.sorted.mkString(", ")}")
    )
  private def int(e: Elem, k: String, default: Long, max: Long = 0xffffffffL): XLResult[Int] =
    attrs(e)
      .get(k)
      .fold[Option[Long]](Some(default))(_.toLongOption)
      .filter(n => n >= 0 && n <= max)
      .map(_.toInt)
      .toRight(fail(e.label, s"invalid $k"))
  private def bits(e: Elem, names: Vector[String], defaults: Int = 0): XLResult[Int] =
    names.zipWithIndex.foldM(0) { case (mask, (key, i)) =>
      attrs(e).get(key) match
        case None => Right(mask | (defaults & (1 << i)))
        case Some("0") | Some("false") => Right(mask)
        case Some("1") | Some("true") => Right(mask | (1 << i))
        case _ => Left(fail(e.label, s"invalid Boolean $key"))
    }
  private def stringsAt(
    r: Biff12.Record,
    start: Int,
    keys: Vector[(String, Boolean)]
  ): XLResult[Vector[(String, String)]] =
    keys
      .filter(_._2)
      .foldM((start, Vector.empty[(String, String)])) { case ((at, values), (key, _)) =>
        r.string(at, 0).map(s => (at + 4 + s.length * 2, values :+ (key -> s)))
      }
      .map(_._2)

  private def header(r: Biff12.Record): XLResult[Elem] = for
    ver <- r.byte(0); min <- r.byte(1); pw <- r.byte(2)
    interval <- (r.byte(4), r.byte(5)).mapN((a, b) => a | (b << 8))
    f <- r.byte(6); sf <- r.byte(8); typ <- r.int(10); rec <- r.int(14); id <- r.int(18)
    cred <- r
      .byte(22)
      .flatMap(i => credentials.lift(i).toRight(r.invalid("unsupported credentials method")))
    values <- stringsAt(
      r,
      23,
      strings.zipWithIndex.map((k, i) => k -> (i == 3 || (sf & (1 << i)) != 0))
    )
  yield node(
    "connection",
    Vector(
      "id" -> java.lang.Integer.toUnsignedString(id),
      "type" -> java.lang.Integer.toUnsignedString(typ),
      "reconnectionMethod" -> java.lang.Integer.toUnsignedString(rec),
      "refreshedVersion" -> ver.toString,
      "minRefreshableVersion" -> min.toString,
      "interval" -> interval.toString,
      "savePassword" -> (if pw == 1 then "1" else "0"),
      "credentials" -> cred
    ) ++ flag(f, common) ++ values
  )

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Elem] =
    fromBinary(path, bytes, XlsbFormula.Context())
  def fromBinary(
    path: String,
    bytes: Array[Byte],
    formulaContext: XlsbFormula.Context
  ): XLResult[Elem] = boundary:
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val items = Vector.newBuilder[Elem]
    var active = Option.empty[Elem]
    val children = mutable.ArrayBuffer.empty[Elem]
    val tables = mutable.ArrayBuffer.empty[Elem]
    var webProps = Option.empty[Elem]
    var textProps = Option.empty[Elem]
    val textFields = mutable.ArrayBuffer.empty[Elem]
    var textCount = Option.empty[Int]
    var tableCount = Option.empty[Int]
    var parameterCount = Option.empty[Int]
    val parameters = mutable.ArrayBuffer.empty[Elem]
    var paramOpen = false
    var extStack = List.empty[Biff12.Extension]
    var nextUid = Option.empty[String]
    var hasUids = false
    var opened = false
    var closed = false
    take(Biff12.foldFrames(path, bytes, ()) { (_, r) =>
      def at(i: Int) = take(r.int(i))
      def b(i: Int) = take(r.byte(i))
      r.kind match
        case 35 | 37 => extStack = take(Biff12.readExtension(r)) :: extStack
        case 36 | 38 =>
          extStack match
            case extension :: rest if extension.kind + 1 == r.kind => extStack = rest
            case _ => break(Left(r.invalid("unexpected connection extension end")))
        case 3072 if Biff12.excelBlock(extStack, 37) && opened && !closed =>
          val uid = take(XlsbStyleUids.text(r))
          active match
            case Some(conn) if conn.attribute(revision, "uid").isEmpty =>
              active = Some(XlsbStyleUids.withRevision16(conn, uid))
            case None if nextUid.isEmpty => nextUid = Some(uid)
            case _ => break(Left(r.invalid("duplicate connection revision UID")))
          hasUids = true
        case k if extStack.nonEmpty =>
          break(Left(r.invalid(s"unsupported connections extension record $k")))
        case 429 if !opened => opened = true
        case 430 if opened && active.isEmpty && nextUid.isEmpty => closed = true
        case 201 if opened && !closed && active.isEmpty =>
          val conn = take(header(r))
          active = Some(nextUid.fold(conn)(uid => XlsbStyleUids.withRevision16(conn, uid)))
          nextUid = None
          children.clear()
        case 202 if active.nonEmpty && webProps.isEmpty && parameterCount.isEmpty =>
          items += active.toList(0).copy(child = children.toVector); active = None
        case 538 if active.nonEmpty && textProps.isEmpty =>
          textProps = Some(take(XlsbTextQuery.read(r))); textFields.clear()
        case 540 if textProps.nonEmpty && textCount.isEmpty => textCount = Some(at(0))
        case 542 if textCount.nonEmpty => textFields += take(XlsbTextQuery.field(r))
        case 541 if textCount.contains(textFields.size) =>
          textProps = textProps.map(
            _.copy(child =
              node("textFields", Vector("count" -> textFields.size.toString), textFields.toVector)
            )
          )
          textCount = None
        case 539 if textProps.nonEmpty && textCount.isEmpty && textFields.nonEmpty =>
          children ++= textProps.toList; textProps = None
        case _ if textProps.nonEmpty => break(Left(r.invalid("invalid text import collection")))
        case 265 if active.nonEmpty && parameterCount.isEmpty && webProps.isEmpty =>
          val n = at(0);
          if n < 1 || n > 65535 then break(Left(r.invalid("invalid connection parameter count")))
          parameterCount = Some(n); parameters.clear()
        case 267 if parameterCount.nonEmpty && !paramOpen =>
          parameters += take(XlsbQueryParameter.read(r, formulaContext)); paramOpen = true
        case 268 if paramOpen && r.payloadSize == 0 => paramOpen = false
        case 266 if !paramOpen && parameterCount.contains(parameters.size) =>
          children += node(
            "parameters",
            Seq("count" -> parameters.size.toString),
            parameters.toVector
          )
          parameterCount = None
        case _ if parameterCount.nonEmpty =>
          break(Left(r.invalid("unexpected record in query parameters")))
        case 203 if active.nonEmpty =>
          val f = b(4)
          val v = take(
            stringsAt(
              r,
              5,
              Vector(
                "connection" -> true,
                "command" -> ((f & 2) != 0),
                "serverCommand" -> ((f & 1) != 0)
              )
            )
          )
          children += node(
            "dbPr",
            v :+ ("commandType" -> java.lang.Integer.toUnsignedString(at(0)))
          )
        case 204 | 206 if active.nonEmpty => ()
        case 205 if active.nonEmpty =>
          val f = b(0) ^ 2
          children += node(
            "olapPr",
            flag(f, olap) ++ Seq("rowDrillCount" -> java.lang.Integer.toUnsignedString(at(1))) ++
              take(stringsAt(r, 6, Vector("localConnection" -> ((b(5) & 1) != 0))))
          )
        case 261 if active.nonEmpty && webProps.isEmpty =>
          val f = at(0); val sf = b(4)
          val mode = html
            .lift(f & 255)
            .getOrElse(break(Left(r.invalid("unsupported web query HTML format"))))
          webProps = Some(
            node(
              "webPr",
              flag(f >>> 8, web) ++ Seq("htmlFormat" -> mode) ++
                take(
                  stringsAt(
                    r,
                    5,
                    Vector(
                      "url" -> ((sf & 4) != 0),
                      "post" -> ((sf & 1) != 0),
                      "editPage" -> ((sf & 2) != 0)
                    )
                  )
                )
            )
          )
        case 263 if webProps.nonEmpty => tableCount = Some(at(0)); tables.clear()
        case 20 if tableCount.nonEmpty => tables += node("m", Seq.empty)
        case 26 if tableCount.nonEmpty => tables += node("x", Seq("v" -> at(0).toString))
        case 24 if tableCount.nonEmpty => tables += node("s", Seq("v" -> take(r.string(0, 0))))
        case 264 if tableCount.contains(tables.size) =>
          webProps = webProps.map(
            _.copy(child =
              Seq(node("tables", Seq("count" -> tables.size.toString), tables.toVector))
            )
          );
          tableCount = None
        case 262 if webProps.isDefined && tableCount.isEmpty =>
          children ++= webProps; webProps = None
        case k => break(Left(r.invalid(s"unsupported connections record $k")))
      Right(())
    })
    val content = items.result()
    val root =
      if hasUids then
        <connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xr16="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" mc:Ignorable="xr16">{
          content
        }</connections>
      else
        <connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{
          content
        }</connections>
    Either.cond(
      opened && closed && active.isEmpty && extStack.isEmpty,
      root,
      fail(path, "incomplete connections part")
    )

  def binary(path: String, xml: Elem): XLResult[Array[Byte]] =
    binary(path, xml, XlsbFormula.Context())
  def binary(path: String, xml: Elem, formulaContext: XlsbFormula.Context): XLResult[Array[Byte]] =
    boundary:
      def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      def reject(msg: String): Nothing = break(Left(fail(path, msg)))
      val rootChildren = xml.child.collect { case e: Elem => e }.toVector
      if rootChildren.exists(_.label != "connection") then
        reject("unsupported top-level connections extension")
      Right(Biff12Out.encode { out =>
        out.record(429)
        rootChildren.foreach { conn =>
          val uidKey = attrs(conn).keySet.filter(k =>
            k.endsWith(":uid") && conn.scope.getURI(k.takeWhile(_ != ':')) == revision
          )
          take(expect(conn, connAttrs ++ uidKey, path))
          val a = attrs(conn)
          if !a.get("name").exists(n => n.nonEmpty && n.length <= 255) then
            reject("missing or invalid connection name")
          val sf = strings.zipWithIndex.foldLeft(0) { case (m, (k, i)) =>
            if a.contains(k) then m | (1 << i) else m
          }
          val cred = credentials.indexOf(a.getOrElse("credentials", "integrated"))
          if cred < 0 then reject("unsupported credentials method")
          out.record(
            201,
            Biff12Out.encode { p =>
              p.byte(take(int(conn, "refreshedVersion", 0, 255)));
              p.byte(take(int(conn, "minRefreshableVersion", 0, 255)))
              p.byte(take(bits(conn, Vector("savePassword")))); p.byte(0);
              p.short(take(int(conn, "interval", 0, 32767)))
              p.short(take(bits(conn, common))); p.short(sf)
              p.int(take(int(conn, "type", 0))); p.int(take(int(conn, "reconnectionMethod", 1)));
              p.int(take(int(conn, "id", -1)))
              p.byte(cred); strings.foreach(k => a.get(k).foreach(p.wideString))
            }
          )
          out.bytes(
            take(XlsbStyleUids.prefixValue(conn.attribute(revision, "uid").map(_.text), 0x1104))
          )
          conn.child.collect { case e: Elem => e }.foreach { child =>
            val ca = attrs(child)
            child.label match
              case "textPr" => out.bytes(take(XlsbTextQuery.write(path, child)))
              case "dbPr" =>
                take(
                  expect(child, Set("connection", "command", "serverCommand", "commandType"), path)
                )
                if child.child.exists(_.isInstanceOf[Elem]) then
                  reject("unsupported database query extension")
                val cx = ca.getOrElse("connection", reject("dbPr requires a connection string"))
                out.record(
                  203,
                  Biff12Out.encode { p =>
                    p.int(take(int(child, "commandType", 2)));
                    p.byte(
                      (if ca.contains("command") then 2
                       else 0) | (if ca.contains("serverCommand") then 1 else 0)
                    )
                    p.wideString(cx); ca.get("command").foreach(p.wideString);
                    ca.get("serverCommand").foreach(p.wideString)
                  }
                );
                out.record(204)
              case "olapPr" =>
                take(expect(child, olap.toSet ++ Set("rowDrillCount", "localConnection"), path))
                if child.child.exists(_.isInstanceOf[Elem]) then
                  reject("unsupported OLAP extension")
                out.record(
                  205,
                  Biff12Out.encode { p =>
                    p.byte(take(bits(child, olap, 62)) ^ 2);
                    p.int(take(int(child, "rowDrillCount", 1000)))
                    p.byte(if ca.contains("localConnection") then 1 else 0);
                    ca.get("localConnection").foreach(p.wideString)
                  }
                );
                out.record(206)
              case "webPr" =>
                take(expect(child, web.toSet ++ Set("htmlFormat", "url", "post", "editPage"), path))
                val mode = html.indexOf(ca.getOrElse("htmlFormat", "none"));
                if mode < 0 then reject("unsupported web query HTML format")
                out.record(
                  261,
                  Biff12Out.encode { p =>
                    p.int(mode | (take(bits(child, web)) << 8))
                    p.byte(
                      (if ca.contains("url") then 4
                       else 0) | (if ca.contains("post") then 1
                                  else 0) | (if ca.contains("editPage") then 2 else 0)
                    )
                    Vector("url", "post", "editPage").foreach(k => ca.get(k).foreach(p.wideString))
                  }
                )
                child.child.collect { case e: Elem => e }.foreach { table =>
                  if table.label != "tables" then reject("unsupported web query child")
                  val xs = table.child.collect { case e: Elem => e }.toVector
                  out.record(263, Biff12Out.encode(_.int(xs.size)))
                  xs.foreach { e =>
                    e.label match
                      case "m" => out.record(20)
                      case "x" => out.record(26, Biff12Out.encode(_.int(take(int(e, "v", -1)))))
                      case "s" =>
                        out.record(
                          24,
                          Biff12Out.encode(
                            _.wideString(attrs(e).getOrElse("v", reject("missing web table name")))
                          )
                        )
                      case _ => reject("unsupported web table selector")
                  };
                  out.record(264)
                };
                out.record(262)
              case "parameters" =>
                take(expect(child, Set("count"), path))
                val entries = child.child.collect { case e: Elem => e }
                if entries.isEmpty || entries.size > 65535 || !entries.forall(
                    _.label == "parameter"
                  ) || take(int(child, "count", entries.size)) != entries.size
                then reject("invalid connection parameters")
                out.record(265, Biff12Out.encode(_.int(entries.size)))
                entries.foreach { entry =>
                  out.record(267, take(XlsbQueryParameter.write(path, entry, formulaContext)));
                  out.record(268)
                }
                out.record(266)
              case kind => reject(s"unsupported connection feature $kind")
          }
          out.record(202)
        };
        out.record(430)
      })
