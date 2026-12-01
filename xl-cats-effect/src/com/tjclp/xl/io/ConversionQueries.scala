package com.tjclp.xl.io

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.Path
import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, UnprefixedAttribute}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbQueryTable, XlsbTableReader}

/**
 * A query table may hang off the worksheet or a specific ListObject. Preserve its owning object.
 */
private[io] object ConversionQueries:
  val typ = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable"
  private final case class Binding(name: String, query: Boolean, columnFields: Map[Long, Int])
  private def binding(path: String, binary: Boolean, data: Array[Byte]): XLResult[Binding] =
    boundary:
      def take[A](v: XLResult[A]) = v.fold(e => break(Left(e)), identity)
      if binary then
        var name = Option.empty[String]; var query = false; val ids = Map.newBuilder[Long, Int]
        take(Biff12.foldFrames(path, data, ()) { (_, r) =>
          if r.kind == 343 then {
            name = Some(take(XlsbTableReader.header(r)).name); query = take(r.int(16)) == 3
          }
          if r.kind == 347 then
            ids += java.lang.Integer.toUnsignedLong(take(r.int(0))) -> take(r.int(20))
          Right(())
        });
        name
          .map(n => Binding(n, query, ids.result()))
          .toRight(XLError.ParseError(path, "missing table"))
      else
        val root = take(
          com.tjclp.xl.ooxml.XmlSecurity
            .parseSafe(new String(data, java.nio.charset.StandardCharsets.UTF_8), path)
        )
        val ids = (root \ "tableColumns" \ "tableColumn").map { c =>
          val id = (c \@ "id").toLongOption.getOrElse(
            break(Left(XLError.ParseError(path, "invalid table column ID")))
          )
          val field = c
            .attribute("queryTableFieldId")
            .map(v =>
              v.text.toIntOption
                .getOrElse(break(Left(XLError.ParseError(path, "invalid query-table field ID"))))
            )
            .getOrElse(0)
          id -> field
        }.toMap
        Right(
          Binding(
            root.attribute("name").fold(root \@ "displayName")(_.text),
            (root \@ "tableType") == "queryTable",
            ids
          )
        )

  def project(
    source: XlsbImport.Package,
    out: ConversionPackage,
    sheets: Vector[(String, String)],
    sourceBinary: Boolean,
    binary: Boolean,
    availableConnections: Set[Long],
    loss: (String, String) => Unit
  ): XLResult[Set[String]] = boundary:
    import ConversionPackage.*
    def take[A](r: XLResult[A]) = r.fold(e => break(Left(e)), identity)
    val walked = mutable.Set.empty[String]
    def rels(owner: String): Relationships =
      val path = relsPath(owner)
      if Option(source.zip.getEntry(path)).isEmpty then Relationships.empty
      else { walked += path; take(source.relationships(path)) }
    var number = 0
    def attach(src: String, dst: String, links: Relationships, table: Option[Binding]): Unit =
      links.findAllByType(typ).foreach { r =>
        val p = take(source.target(src, r)); walked += p; number += 1
        val sides = rels(p)
        def content(): XLResult[Array[Byte]] = boundary:
          def check[A](r: XLResult[A]) = r.fold(e => break(Left(e)), identity)
          def bad(reason: String): Nothing = break(Left(XLError.ParseError(p, reason)))
          if sides.relationships.nonEmpty then bad("query table has unsupported relationships")
          val root =
            if sourceBinary then check(XlsbQueryTable.read(p, check(source.part(p))))
            else check(source.xmlPart(p))
          if !(root \@ "connectionId").toLongOption.exists(availableConnections) then
            bad("query table refers to an omitted or missing connection")
          table.foreach { binding =>
            val fs = (root \ "queryTableRefresh" \ "queryTableFields" \ "queryTableField")
            fs.foreach { f =>
              (f \@ "tableColumnId").toLongOption.filter(_ > 0).foreach { col =>
                if !binding.columnFields.get(col).exists(id => (f \@ "id").toIntOption.contains(id))
                then bad("query table and ListObject field IDs disagree")
              }
            }
          }
          if binary then XlsbQueryTable.write(p, root) else Right(xmlBytes(root))
        content() match
          case Left(e) => loss(p, e.message)
          case Right(bytes) =>
            val path = s"xl/queryTables/queryTable$number." + (if binary then "bin" else "xml")
            out.add(
              path,
              bytes,
              if binary then "application/vnd.ms-excel.queryTable"
              else "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"
            )
            take(out.attach(dst, typ, path))
            table.foreach { data =>
              if binary then
                val original = take(out.bytes(dst)); val result = original.clone();
                val b = ByteBuffer.wrap(result).order(ByteOrder.LITTLE_ENDIAN)
                take(Biff12.foldFrames(dst, original, ()) { (_, f) =>
                  if f.kind == 343 then b.putInt(f.payloadOffset + 16, 3)
                  else if f.kind == 347 then
                    b.putInt(
                      f.payloadOffset + 20,
                      data.columnFields
                        .getOrElse(java.lang.Integer.toUnsignedLong(take(f.int(0))), 0)
                    )
                  Right(())
                });
                out.add(dst, result, "application/vnd.ms-excel.table")
              else
                take(out.editXml(dst) { t =>
                  def set(x: Elem, k: String, v: String) =
                    x.copy(attributes = new UnprefixedAttribute(k, v, x.attributes.remove(k)))
                  set(t, "tableType", "queryTable").copy(child = t.child.map {
                    case a: Elem if a.label == "tableColumns" =>
                      a.copy(child = a.child.map {
                        case c: Elem if c.label == "tableColumn" =>
                          (c \@ "id").toLongOption
                            .flatMap(data.columnFields.get)
                            .filter(_ != 0)
                            .fold(c)(id =>
                              set(c, "queryTableFieldId", java.lang.Integer.toUnsignedString(id))
                            )
                        case n => n
                      })
                    case n => n
                  })
                })
            }
      }
    sheets.foreach { (src, dst) =>
      val old = rels(src); attach(src, dst, old, None)
      val owned = old.findAllByType(XmlUtil.relTypeTable).toVector.flatMap { r =>
        val t = take(source.target(src, r)); val path = relsPath(t)
        val links = rels(t)
        links.relationships
          .filterNot(_.`type` == typ)
          .foreach(r => loss(path, s"unsupported table relationship ${r.`type`}"))
        val table = take(binding(t, sourceBinary, take(source.part(t))))
        if table.query && links.findByType(typ).isEmpty then
          loss(t, "query ListObject has no query-table relationship")
        Option.when(links.findByType(typ).isDefined)((t, links, table))
      }
      if owned.nonEmpty then
        val targets = take(out.relations(dst))
          .findAllByType(XmlUtil.relTypeTable)
          .map { r =>
            val p = Path
              .of(parent(dst))
              .resolve(r.target)
              .normalize()
              .toString
              .replace('\\', '/')
              .stripPrefix("/")
            take(binding(p, binary, take(out.bytes(p)))).name -> p
          }
          .toMap
        owned.foreach { (t, l, b) =>
          targets.get(b.name) match
            case Some(target) if b.query => attach(t, target, l, Some(b))
            case _ => loss(t, "no matching destination query ListObject")
        }
    }
    Right(walked.toSet)
