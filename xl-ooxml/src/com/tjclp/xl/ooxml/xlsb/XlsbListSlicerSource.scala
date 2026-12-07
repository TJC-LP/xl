package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import scala.util.boundary, boundary.break
import scala.xml.Elem

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.worksheet.AutoFilterCodec
import com.tjclp.xl.sheets.AutoFilterState

/**
 * A table slicer uses persistent table and field IDs. Its selection lives in the table AutoFilter.
 */
private[xl] object XlsbListSlicerSource:
  final case class Table(id: Long, name: String, fields: Map[Long, String])
  private def xml(path: String, data: Array[Byte]) =
    XmlSecurity.parseSafe(new String(data, java.nio.charset.StandardCharsets.UTF_8), path)
  def read(path: String, data: Array[Byte], binary: Boolean): XLResult[Table] = boundary:
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    def bad(detail: String): Nothing = break(Left(XLError.ParseError(path, detail)))
    val (id, name, fields) = if binary then
      var head = Option.empty[XlsbTableReader.Header]
      val entries = Vector.newBuilder[(Long, String)]
      take(Biff12.foldWithContext(path, data, ()) { (_, r, ctx) =>
        if ctx.isEmpty then
          r.kind match
            case 343 =>
              if head.nonEmpty then bad("duplicate table header")
              head = Some(take(XlsbTableReader.header(r)))
            case 347 =>
              entries += Integer.toUnsignedLong(take(r.int(0))) -> take(
                XlsbTableReader.columnHeader(r)
              )._1
            case _ => ()
        Right(())
      })
      val h = head.getOrElse(bad("missing table header"))
      (h.id, h.name, entries.result())
    else
      val t = take(xml(path, data))
      def id(e: Elem) = (e \@ "id").toLongOption.getOrElse(bad("missing table or field ID"))
      val fs = (t \ "tableColumns" \ "tableColumn").collect { case c: Elem =>
        id(c) -> XmlUtil.decodeXstring(c \@ "name")
      }.toVector
      (
        id(t),
        XmlUtil.decodeXstring(
          t.attribute("name").orElse(t.attribute("displayName")).fold("")(_.text)
        ),
        fs
      )
    if id < 1 || id > 0xffffffffL || name.isEmpty || fields.isEmpty || fields.exists((n, v) =>
        n < 1 || n > 0xffffffffL || v.isEmpty
      ) || fields.distinctBy(_._1).size != fields.size
    then bad("invalid table or field IDs")
    Right(Table(id, name, fields.toMap))

  private def span(path: String, bytes: Array[Byte]): XLResult[Option[(Int, Int)]] = boundary:
    var start = -1; var end = -1; var column = false
    Biff12
      .foldWithContext(path, bytes, ()) { (_, r, blocks) =>
        def bad = break(Left(r.invalid("untranslated or malformed table AutoFilter")))
        if blocks.isEmpty && r.kind == 161 then
          if start >= 0 then bad
          start = r.frameOffset
        else if start >= 0 && end < 0 then
          if blocks.isEmpty then
            r.kind match
              case 163 if !column => column = true
              case 164 if column => column = false
              case 162 if !column => end = r.endOffset
              case _ if !column => bad
              case _ => ()
          else if !column then bad
        Right(())
      }
      .flatMap(_ =>
        if start >= 0 && end < 0 then Left(XLError.ParseError(path, "missing table AutoFilter end"))
        else Right(Option.when(start >= 0)(start -> end))
      )

  def filter(path: String, bytes: Array[Byte], binary: Boolean): XLResult[Option[AutoFilterState]] =
    boundary:
      def bad(s: String) = break(Left(XLError.ParseError(path, s)))
      if binary then
        span(path, bytes).flatMap {
          case None => Right(None)
          case Some((a, b)) =>
            XlsbFilters
              .read(path, Arrays.copyOfRange(bytes, a, b), filterPart = true)
              .flatMap(i =>
                Either.cond(
                  !i.opaqueColumns,
                  i.state,
                  XLError.ParseError(path, "untranslated table filter criteria")
                )
              )
        }
      else
        xml(path, bytes).map { root =>
          val all = (root \ "autoFilter").collect { case e: Elem => e }
          if all.size > 1 then bad("duplicate table AutoFilter")
          all.headOption.map { e =>
            val losses = AutoFilterCodec.conversionLosses(e)
            if losses.nonEmpty then bad(losses.mkString(", "))
            AutoFilterCodec.read(e).getOrElse(bad("invalid table AutoFilter"))
          }
        }

  def withFilter(
    path: String,
    bytes: Array[Byte],
    binary: Boolean,
    next: AutoFilterState.Filtered
  ): XLResult[Array[Byte]] = boundary:
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    if binary then
      val raw = take(XlsbFilters.write(Some(next)))
      val (a, b) = take(span(path, bytes)).getOrElse(
        break(Left(XLError.ParseError(path, "missing destination table AutoFilter")))
      )
      Right(bytes.take(a) ++ raw ++ bytes.drop(b))
    else
      val root = take(xml(path, bytes))
      if (root \ "autoFilter").size != 1 then
        break(Left(XLError.ParseError(path, "missing destination table AutoFilter")))
      val rewritten = root.copy(child = root.child.map {
        case e: Elem if e.label == "autoFilter" =>
          AutoFilterCodec.merge(None, next).copy(scope = e.scope)
        case n => n
      })
      Right(XmlUtil.compact(rewritten).getBytes(java.nio.charset.StandardCharsets.UTF_8))
