package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets.UTF_8
import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, Null, UnprefixedAttribute}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}

/**
 * Append only the DXFs actually used by converted pivot areas. Previously emitted CF and filter
 * indices remain valid.
 */
private[xl] object PivotDxfTable:
  private final case class Bin(
    begin: Option[Biff12.Record],
    end: Option[Biff12.Record],
    rows: Vector[Biff12.Record],
    insert: Int,
    palette: Vector[String] = Vector.empty
  )
  private def binary(path: String, data: Array[Byte]): XLResult[Bin] =
    Biff12
      .fold(path, data, 278, 279, Bin(None, None, Vector.empty, -1)) { (s, r) =>
        r.kind match
          case 475 =>
            r.int(0)
              .map(v => s.copy(palette = s.palette :+ ("FF" + XlsbStyleXml.rgba(v).takeRight(6))))
          case 505 if s.begin.isEmpty && s.end.isEmpty => Right(s.copy(begin = Some(r)))
          case 506 if s.begin.nonEmpty && s.end.isEmpty => Right(s.copy(end = Some(r)))
          case 507 if s.begin.nonEmpty && s.end.isEmpty => Right(s.copy(rows = s.rows :+ r))
          case 505 | 506 | 507 => Left(r.invalid("invalid differential style collection"))
          case 508 | 565 | 279 if s.insert < 0 => Right(s.copy(insert = r.frameOffset))
          case _ => Right(s)
      }
      .flatMap { s =>
        s.begin match
          case Some(b) =>
            b.int(0)
              .flatMap(n =>
                Either.cond(
                  s.end.isDefined && n == s.rows.size && b.payloadSize == 4,
                  s,
                  b.invalid("invalid differential style count")
                )
              )
          case None => Right(s)
      }
  def append(
    path: String,
    target: Array[Byte],
    extras: Vector[Array[Byte]]
  ): XLResult[Array[Byte]] =
    binary(path, target).map(append(target, _, extras))

  private def append(target: Array[Byte], s: Bin, extras: Vector[Array[Byte]]): Array[Byte] =
    val added =
      Biff12Out.encode(o => extras.foreach(o.record(507, _)))
    val begin = Biff12Out.encode(_.record(505, Biff12Out.encode(_.int(s.rows.size + extras.size))))
    (s.begin, s.end) match
      case (Some(start), Some(end)) =>
        target.take(start.frameOffset) ++ begin ++ target.slice(
          start.endOffset,
          end.frameOffset
        ) ++ added ++ target.drop(end.frameOffset)
      case _ =>
        target.take(s.insert) ++ begin ++ added ++ Biff12Out.encode(_.record(506)) ++ target
          .drop(s.insert)

  private def xml(path: String, data: Array[Byte]) =
    XmlSecurity.parseSafe(new String(data, UTF_8), path)
  private def kids(e: Elem) = e.child.collect { case x: Elem => x }.toVector
  private def xmlRows(e: Elem) =
    kids(e).find(_.label == "dxfs").toList.toVector.flatMap(kids).filter(_.label == "dxf")
  def open(
    srcPath: String,
    source: Array[Byte],
    targetPath: String,
    target: Array[Byte],
    srcBinary: Boolean,
    dstBinary: Boolean,
    numFmts: Map[Int, Int]
  ): XLResult[Palette] = boundary:
    def take[A](r: XLResult[A]) = r.fold(e => break(Left(e)), identity)
    val sourceBin = Option.when(srcBinary)(take(binary(srcPath, source)))
    val sourceXml = Option.unless(srcBinary)(take(xml(srcPath, source)))
    val from: Vector[() => XLResult[Elem]] = sourceBin
      .map(_.rows.map(r => () => PivotDxfProperties.decode(srcPath, r)))
      .getOrElse(sourceXml.toList.toVector.flatMap(xmlRows).map(e => () => Right(e)))
    val book = Option.unless(dstBinary)(take(xml(targetPath, target)))
    val stream = Option.when(dstBinary)(take(binary(targetPath, target)))
    def colors(b: Option[Bin], x: Option[Elem]) = b
      .map(_.palette)
      .getOrElse(
        x.toList
          .flatMap(r =>
            (r \ "colors" \ "indexedColors" \ "rgbColor")
              .map(n => "FF" + (n \@ "rgb").takeRight(6).toUpperCase(java.util.Locale.ROOT))
          )
          .toVector
      )
    val old = colors(sourceBin, sourceXml); val fresh = colors(stream, book)
    def swatch(xs: Vector[String], i: Int) = xs
      .lift(i)
      .orElse(com.tjclp.xl.ooxml.style.ColorHelpers.indexedColorToRgb(i).collect {
        case com.tjclp.xl.styles.color.Color.Rgb(n) => f"${n}%08X"
      })
    val overrideColors = (0 until 64).flatMap { i =>
      swatch(old, i).filterNot(v => swatch(fresh, i).contains(v)).map(i -> _)
    }.toMap
    Right(new Palette(srcPath, target, from, book, stream, numFmts, overrideColors))
  final class Palette private[PivotDxfTable] (
    path: String,
    target: Array[Byte],
    from: Vector[() => XLResult[Elem]],
    book: Option[Elem],
    stream: Option[Bin],
    numFmts: Map[Int, Int],
    overrideColors: Map[Int, String]
  ):
    private val base = stream.fold(book.fold(0)(e => xmlRows(e).size))(_.rows.size)
    private val imported = mutable.LinkedHashMap.empty[Int, (Int, Elem, Array[Byte])]
    def changed: Boolean = imported.nonEmpty
    def ids(requested: Vector[Int]): XLResult[Map[Int, Int]] =
      requested.distinct.sorted
        .filterNot(imported.contains)
        .traverse { id =>
          from.lift(id).toRight(XLError.ParseError(path, s"unresolved pivot dxfId $id")).flatMap {
            reader =>
              reader().flatMap { raw =>
                def remap(n: Elem): Elem =
                  val nested = n.copy(child = n.child.map { case c: Elem => remap(c); case v => v })
                  if n.label == "numFmt" then
                    n.attribute("numFmtId")
                      .flatMap(_.text.toIntOption)
                      .flatMap(numFmts.get)
                      .fold(nested)(id =>
                        nested.copy(attributes =
                          new UnprefixedAttribute(
                            "numFmtId",
                            id.toString,
                            n.attributes.remove("numFmtId")
                          )
                        )
                      )
                  else if Set("fgColor", "bgColor", "color")(n.label) then
                    n.attribute("indexed")
                      .flatMap(_.text.toIntOption)
                      .flatMap(overrideColors.get)
                      .fold(nested)(rgb =>
                        nested.copy(attributes =
                          new UnprefixedAttribute("rgb", rgb, n.attributes.remove("indexed"))
                        )
                      )
                  else nested
                val e = remap(raw)
                val wire =
                  if stream.isDefined then PivotDxfProperties.encode(path, e)
                  else Right(Array.emptyByteArray)
                wire.map(b => (id, e, b))
              }
          }
        }
        .map { rows =>
          rows.foreach { (id, e, b) => imported.update(id, (base + imported.size, e, b)) }
          requested.map(i => i -> imported(i)._1).toMap
        }
    def bytes: Array[Byte] =
      val n = base + imported.size
      stream match
        case Some(s) =>
          append(target, s, imported.valuesIterator.map(_._3).toVector)
        case None =>
          val root = book.toList(0)
          val existing = kids(root).find(_.label == "dxfs")
          val original = existing.getOrElse(XmlUtil.elem("dxfs")().copy(scope = root.scope))
          val (before, tail) = original.child.span(_.label != "extLst")
          val group = original.copy(
            attributes =
              new UnprefixedAttribute("count", n.toString, original.attributes.remove("count")),
            child = before ++ imported.valuesIterator.map(_._2).toVector ++ tail
          )
          val rebuilt =
            if existing.isDefined then
              root.child.map { case e: Elem if e.label == "dxfs" => group; case x => x }
            else {
              val (front, back) =
                root.child.span(x => !Set("tableStyles", "colors", "extLst")(x.label));
              front ++ (group +: back)
            }
          XmlUtil.compact(root.copy(child = rebuilt)).getBytes(UTF_8)
