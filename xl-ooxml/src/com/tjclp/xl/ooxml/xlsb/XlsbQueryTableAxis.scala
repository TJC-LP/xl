package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import cats.syntax.all.*
import scala.collection.mutable
import scala.util.boundary, boundary.break
import com.tjclp.xl.context.XlsbAxisStep
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.tables.TableSpec

/**
 * Structural edits of an external ListObject keep its connection and use the query's own field IDs.
 */
private[xlsb] object XlsbQueryTableAxis:
  private val queryType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable"
  final case class Plan(
    part: String,
    bytes: Array[Byte],
    fieldIds: Map[Long, Int],
    changed: Boolean
  ):
    def bind(table: String, data: Array[Byte]): XLResult[Array[Byte]] =
      if fieldIds.isEmpty then Right(data)
      else
        val result = data.clone(); val b = ByteBuffer.wrap(result).order(ByteOrder.LITTLE_ENDIAN)
        Biff12
          .foldWithContext(table, data, ()) { (_, r, blocks) =>
            if blocks.isEmpty && r.kind == 347 then
              for id <- r.int(0); _ <- r.int(20)
              yield {
                fieldIds
                  .get(Integer.toUnsignedLong(id))
                  .foreach(i => b.putInt(r.payloadOffset + 20, i));
                ()
              }
            else Right(())
          }
          .map(_ => result)
  private final case class Field(
    id: Int,
    col: Long,
    flags: Int,
    name: Option[String],
    begin: Biff12.Record,
    end: Biff12.Record,
    prefix: Int,
    knownPrefix: Boolean
  )

  def removeOwned(
    owner: String,
    access: XlsbObjectReader.Access,
    catalog: XlsbObjectParts.Catalog
  ): XLResult[Vector[String]] =
    if !access.hasRelationships(owner) then Right(Vector.empty)
    else
      access
        .relationships(owner)
        .flatMap(_.findAllByType(queryType).toVector.flatTraverse { r =>
          for
            part <- access.resolve(owner, r)
            _ <- Either.cond(
              !r.targetMode.contains("External") && catalog.exclusive(part, owner),
              (),
              XLError.UnsupportedCapability(
                "remove XLSB query table",
                owner,
                "shared or external query table relationship"
              )
            )
            _ <-
              if !access.hasRelationships(part) then Right(())
              else
                access
                  .relationships(part)
                  .flatMap(rs =>
                    Either.cond(
                      rs.relationships.isEmpty,
                      (),
                      XLError.UnsupportedCapability(
                        "remove XLSB query table",
                        part,
                        "query definition owns additional dependent parts"
                      )
                    )
                  )
          yield Vector(part, XlsbObjectParts.relsPath(part)).filter(catalog.paths)
        })

  def prepare(
    table: String,
    source: Array[Byte],
    before: TableSpec,
    after: TableSpec,
    steps: Vector[XlsbAxisStep],
    access: XlsbObjectReader.Access,
    catalog: XlsbObjectParts.Catalog,
    connections: => XLResult[Set[Long]]
  ): XLResult[Option[Plan]] = boundary:
    def value[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    def bad(p: String, m: String): Nothing = break(Left(XLError.ParseError(p, m)))
    def unsupported(p: String, m: String): Nothing =
      break(Left(XLError.UnsupportedCapability("edit XLSB query table", p, m)))
    val old = before.columns.map(_.id); val next = after.columns.map(_.id)
    if steps.isEmpty || before.range == after.range && old == next then break(Right(None))
    val ids = mutable.Map.empty[Long, Int]; var kind = Option.empty[Int]
    value(Biff12.foldWithContext(table, source, ()) { (_, r, blocks) =>
      if blocks.isEmpty then
        r.kind match
          case 343 => kind = Some(value(r.int(16)))
          case 347 =>
            val id = Integer.toUnsignedLong(value(r.int(0)));
            if ids.contains(id) then bad(table, "duplicate table column ID")
            ids.update(id, value(r.int(20)))
          case _ => ()
      Right(())
    })
    if !kind.contains(3) then break(Right(None))
    if before.showHeaderRow != after.showHeaderRow || before.showTotalsRow != after.showTotalsRow
    then unsupported(table, "the query header or totals mode changed")
    if ids.keySet != old.toSet || !access.hasRelationships(table) then
      bad(table, "query table column catalog or relationship is missing")
    val qrels = value(access.relationships(table)).findAllByType(queryType).toVector
    if qrels.size != 1 || qrels(0).targetMode.contains("External") then
      bad(table, "expected one local query table relationship")
    val path = value(access.resolve(table, qrels(0)))
    if !catalog.exclusive(path, table) then
      unsupported(path, "the query definition has another source owner")
    val original = value(access.bytes(path))
    val phys = value(
      Biff12.foldWithContext(path, original, Vector.empty[Biff12.Record])((a, r, blocks) =>
        Right(if blocks.isEmpty then a :+ r else a)
      )
    )
    def one(k: Int): Biff12.Record = phys.filter(_.kind == k) match
      case Vector(r) => r
      case _ => bad(path, s"expected one query table record $k")
    val header = one(447)
    if !value(connections).contains(Integer.toUnsignedLong(value(header.int(6)))) then
      bad(path, "unresolved query data connection")
    def geometry(edited: Array[Byte]): Array[Byte] = steps.foldLeft(edited) { (bytes, step) =>
      value(
        XlsbAxisGeometry(
          path,
          bytes,
          XlsbFormulaGridEdit.Edit(
            "",
            if step.rows then XlsbFormulaGridEdit.Axis.Rows else XlsbFormulaGridEdit.Axis.Columns,
            step.first,
            step.delta
          ),
          table = true
        )
      )
    }
    if !phys.exists(_.kind == 449) then
      if ids.values.exists(_ != 0) || phys.exists(r => Set(455, 456, 457, 458)(r.kind)) then
        bad(path, "query binding without a refresh-field collection")
      if old != next then
        unsupported(path, "a query without saved fields cannot be rebound to a new schema")
      val mapped = geometry(original)
      break(Right(Some(Plan(path, mapped, Map.empty, !java.util.Arrays.equals(original, mapped)))))
    val first = one(455); val last = one(456); val ref = one(449)
    val following =
      phys.iterator.zip(phys.iterator.drop(1)).map((start, end) => start.frameOffset -> end).toMap
    val preceding =
      phys.iterator.zip(phys.iterator.drop(1)).map((a, b) => b.frameOffset -> a.endOffset).toMap
    val fs = phys.filter(_.kind == 457).map { r =>
      val flags = value(r.int(0)); val id = value(r.int(4));
      val col = Integer.toUnsignedLong(value(r.int(8)))
      val name = Option.when((flags & 16) != 0)(value(r.string(12, 255)))
      val close = following
        .get(r.frameOffset)
        .filter(_.kind == 458)
        .getOrElse(bad(path, "query field has no matching end"))
      if r.frameOffset <= first.frameOffset || close.endOffset > last.frameOffset || id < 1 || id > 65535
      then bad(path, "invalid query field identity or placement")
      val previous = preceding.getOrElse(r.frameOffset, r.frameOffset)
      val known = previous == r.frameOffset || {
        val gap = java.util.Arrays.copyOfRange(original, previous, r.frameOffset)
        value(
          Biff12.foldFrames(path, gap, Vector.empty[Biff12.Record])((a, v) => Right(a :+ v))
        ) match
          case Vector(a, uid, end) =>
            a.kind == 37 && uid.kind == 3072 && uid.payloadSize == 16 && end.kind == 38
          case _ => false
      }
      Field(id, col, flags, name, r, close, if known then previous else r.frameOffset, known)
    }
    if fs.size != value(first.int(0)) || fs.map(_.id).distinct.size != fs.size then
      bad(path, "duplicate query field ID or field count mismatch")
    val bound = fs.filter(_.col != 0); val byCol = bound.map(x => x.col -> x).toMap
    if byCol.size != bound.size || bound.exists(f => !ids.get(f.col).contains(f.id)) ||
      ids.exists((id, qid) => qid != 0 && !byCol.get(id).exists(_.id == qid))
    then bad(path, "query and table field IDs disagree")
    val kept = next.toSet
    val added = next.filterNot(ids.contains); val deleted = old.filterNot(kept).flatMap(byCol.get)
    val replacement = Vector.newBuilder[XlsbRecordEdits.Replacement]
    def patch(r: Biff12.Record, b: Array[Byte]): Unit = {
      replacement += XlsbRecordEdits.Replacement(
        r.frameOffset,
        r.endOffset,
        Biff12Out.encode(_.record(r.kind, b))
      );
      ()
    }
    val newIds = mutable.LinkedHashMap.empty[Long, Int]
    if added.nonEmpty || deleted.nonEmpty then
      val refresh = ref.payloadBytes
      if refresh.length != 10 then unsupported(path, "unmodeled query refresh header")
      val q = ByteBuffer.wrap(refresh).order(ByteOrder.LITTLE_ENDIAN)
      if q.getShort(6) != 0 || q.getShort(8) != 0 then
        unsupported(path, "the query has unbound edge columns")
      if deleted.exists(f => (f.flags & 4) != 0) then
        unsupported(path, "the edit removes the generated row-number field")
      if !bound.exists(f => kept(f.col) && (f.flags & 1) == 0) then
        unsupported(path, "the edit removes all data-source fields")
      def key(s: String) = s.toLowerCase(java.util.Locale.ROOT)
      val frequencies = fs.flatMap(_.name.map(key)).groupMapReduce(identity)(_ => 1)(_ + _)
      val deletedNames = deleted.filter(f => (f.flags & 1) == 0).map { f =>
        val name = f.name
          .filter(_.nonEmpty)
          .getOrElse(unsupported(path, "a removed data-source field has no saved provider name"))
        if !frequencies.get(key(name)).contains(1) then
          unsupported(path, "a removed provider field name is ambiguous")
        name
      }
      if deleted.exists(!_.knownPrefix) || added.nonEmpty && bound.exists(!_.knownPrefix) then
        unsupported(path, "unmodeled query field prefix depends on its column")
      deleted.foreach(f =>
        replacement += XlsbRecordEdits.Replacement(
          f.begin.frameOffset,
          f.end.endOffset,
          Array.emptyByteArray
        )
      )
      val used = mutable.Set.from(fs.map(_.id)); var nextId = q.getInt(2)
      if nextId < 1 || nextId > 65535 then unsupported(path, "invalid next query field ID")
      def advance(): Unit = if nextId == 65535 then {
        nextId = 1; q.putShort(0, (q.getShort(0) | 8).toShort); ()
      } else nextId += 1
      // Insert a user field relative to a surviving source column, preserving opaque sibling records.
      val blocks = mutable.LinkedHashMap.empty[Int, java.io.ByteArrayOutputStream]
      if added.nonEmpty && bound.map(_.col) != old.filter(byCol.contains) then
        unsupported(path, "the source query fields are ordered differently from their ListObject")
      var nextAnchor = last.frameOffset
      val anchors = next.reverseIterator.map { k =>
        val at = nextAnchor; byCol.get(k).foreach(f => nextAnchor = f.prefix); k -> at
      }.toMap
      next.zipWithIndex.foreach { (id, i) =>
        if !ids.contains(id) then
          if used.size >= 65535 then unsupported(path, "query field IDs exhausted")
          while used(nextId) do advance()
          val allocated = nextId; used += allocated; newIds.update(id, allocated); advance()
          val at = anchors(id)
          val chunk = Biff12Out.encode { o =>
            o.record(
              457,
              Biff12Out.encode { p =>
                p.int(17); p.int(allocated); p.int(id.toInt); p.wideString(after.columns(i).name)
              }
            );
            o.record(458)
          }
          blocks.getOrElseUpdate(at, new java.io.ByteArrayOutputStream()).write(chunk)
      }
      blocks.foreach((at, b) => replacement += XlsbRecordEdits.Replacement(at, at, b.toByteArray))
      if added.nonEmpty then
        if used.size < 65535 then while used(nextId) do advance()
        q.putInt(2, nextId); patch(ref, refresh)
      val count = first.payloadBytes;
      if count.length != 4 then unsupported(path, "unmodeled query field count")
      ByteBuffer
        .wrap(count)
        .order(ByteOrder.LITTLE_ENDIAN)
        .putInt(fs.size - deleted.size + added.size);
      patch(first, count)
      if deletedNames.nonEmpty then
        val existing = phys.filter(_.kind == 453).map(r => value(r.string(0, 255))).toVector
        val oldNames = existing.map(key).toSet;
        val names = deletedNames.filterNot(n => oldNames(key(n)))
        if names.nonEmpty then
          val append = Biff12Out.encode { o =>
            names.foreach(n => { o.record(453, Biff12Out.encode(_.wideString(n))); o.record(454) })
          }
          phys.find(_.kind == 451) match
            case Some(h) =>
              val end = one(452);
              if value(h.int(0)) != existing.size then
                bad(path, "deleted query field count mismatch")
              patch(h, Biff12Out.encode(_.int(existing.size + names.size)));
              replacement += XlsbRecordEdits.Replacement(end.frameOffset, end.frameOffset, append)
            case None =>
              val at = last.endOffset
              replacement += XlsbRecordEdits.Replacement(
                at,
                at,
                Biff12Out.encode { o =>
                  o.record(451, Biff12Out.encode(_.int(names.size))); o.bytes(append); o.record(452)
                }
              )
    val edited =
      XlsbRecordEdits.replace(original, replacement.result().sortBy(v => (v.from, v.until)))
    val mapped = geometry(edited)
    Right(Some(Plan(path, mapped, newIds.toMap, !java.util.Arrays.equals(original, mapped))))
