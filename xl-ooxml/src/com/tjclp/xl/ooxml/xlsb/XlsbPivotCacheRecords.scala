package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/**
 * One cache row can contain an implicit sequence dictated by its cache fields (BrtPCRRecord) or an
 * explicitly typed sequence (BrtPCRRecordDt). Emit typed records to preserve each value.
 */
private[xl] object XlsbPivotCacheRecords:
  final case class Field(kind: Int, dictionarySize: Int = 0):
    def accepts(e: Elem): Boolean =
      if e.label == "x" then
        e.attribute("v").flatMap(_.text.toLongOption).exists(i => i >= 0 && i < dictionarySize)
      else true

  def fieldTypes(cache: Elem): Vector[Field] =
    def yes(e: scala.xml.Node, k: String) =
      e.attribute(k).exists(a => a.text == "1" || a.text == "true")
    (cache \ "cacheFields" \ "cacheField").toVector
      .filterNot(f => f.attribute("databaseField").exists(s => Set("0", "false")(s.text)))
      .map { f =>
        val shared = (f \ "sharedItems").headOption
        val size = shared.fold(0)(_.child.count(_.isInstanceOf[Elem]))
        if size > 0 then Field(26, size)
        else if shared.exists(yes(_, "containsNumber")) then Field(21)
        else if shared.exists(d =>
            yes(d, "containsDate") && d
              .attribute("containsString")
              .exists(v => Set("0", "false")(v.text))
          )
        then Field(25)
        else Field(24)
      }

  def fromBinary(path: String, bytes: Array[Byte], fields: Vector[Field]): XLResult[Elem] =
    boundary:
      def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      val rows = Vector.newBuilder[Elem]
      val current = mutable.ArrayBuffer.empty[Elem]
      var inRow = false
      var expected = -1
      var seen = 0
      def finish(): Unit = if inRow then
        if current.size != fields.size then
          break(Left(XLError.ParseError(path, "pivot row has the wrong number of values")))
        rows += XmlUtil.elem("r")(current.toVector*); current.clear(); inRow = false; seen += 1
      var closed = false
      take(Biff12.foldFrames(path, bytes, ()) { (_, r) =>
        if closed || expected == -1 && r.kind != 193 then
          break(Left(r.invalid("unexpected pivot cache record")))
        r.kind match
          case 193 if r.frameOffset == 0 && r.payloadSize == 4 =>
            expected = take(r.int(0));
            if expected < 0 then break(Left(r.invalid("invalid pivot row count")))
          case 194 if r.payloadSize == 0 => finish(); closed = true
          case 34 if r.payloadSize == 0 => finish(); inRow = true
          case 33 =>
            finish()
            var at = 0
            val items = fields.map { k =>
              val (e, next) = take(XlsbPivotValues.read(r, at, k.kind));
              if !k.accepts(e) then break(Left(r.invalid("invalid pivot dictionary index")))
              at = next; e
            }
            if at != r.payloadSize then
              break(Left(r.invalid("pivot row width disagrees with its cache fields")))
            rows += XmlUtil.elem("r")(items*); seen += 1
          case k if inRow && k >= 20 && k <= 26 =>
            val (v, end) = take(XlsbPivotValues.read(r, 0, k))
            if end != r.payloadSize then break(Left(r.invalid("extra bytes in pivot cache value")))
            if !fields.lift(current.size).exists(_.accepts(v)) then
              break(Left(r.invalid("invalid pivot cache item position or index")))
            current += v
          case k => break(Left(r.invalid(s"unsupported pivot records record $k")))
        Right(())
      })
      if expected != seen || !closed then
        break(Left(XLError.ParseError(path, "pivot cache record count mismatch")))
      val xml =
        <pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count={
          seen.toString
        }>{rows.result()}</pivotCacheRecords>
      Right(xml)

  def binary(path: String, xml: Elem, fields: Vector[Field]): XLResult[Array[Byte]] = boundary:
    val rows = xml.child.collect { case e: Elem => e }.toVector
    if xml.label != "pivotCacheRecords" || rows.exists(e =>
        e.label != "r" || e.attributes.nonEmpty
      ) || xml.attributes.asAttrMap.keySet.exists(k =>
        k != "count" && !(k.endsWith(":Ignorable") && xml.getNamespace(
          k.takeWhile(_ != ':')
        ) == "http://schemas.openxmlformats.org/markup-compatibility/2006")
      ) || xml.attribute("count").exists(_.text.toIntOption != Some(rows.size))
    then break(Left(XLError.ParseError(path, "unsupported pivot records content")))
    Right(Biff12Out.encode { out =>
      out.record(193, Biff12Out.encode(_.int(rows.size)))
      rows.foreach { row =>
        val items = row.child.collect { case e: Elem => e }
        if items.size != fields.size then
          break(Left(XLError.ParseError(path, "pivot row has wrong number of items")))
        out.record(34)
        items.zip(fields).foreach { (e, field) =>
          if !field.accepts(e) then
            break(Left(XLError.ParseError(path, "invalid pivot dictionary index")))
          if e.attributes.asAttrMap.keySet.diff(Set("v")).nonEmpty || e.child.exists(
              _.isInstanceOf[Elem]
            )
          then break(Left(XLError.ParseError(path, "unsupported pivot record value metadata")))
          val (k, b) = XlsbPivotValues.write(e).fold(err => break(Left(err)), identity)
          out.record(k, b)
        }
      }
      out.record(194)
    })
