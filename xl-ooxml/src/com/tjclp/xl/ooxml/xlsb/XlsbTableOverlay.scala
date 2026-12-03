package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row}
import com.tjclp.xl.context.XlsbAxisStep
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.tables.{TableColumn, TableSpec}

/**
 * Patch a source TABLE part against an edited TableSpec. Non-projected style IDs, query fields,
 * calculated-column formulas, column revision IDs and table extensions retain their source bytes.
 */
private[xl] object XlsbTableOverlay:
  import XlsbWorksheetSpans.*
  private final case class ColumnBlock(
    id: Long,
    start: Biff12.Record,
    end: Biff12.Record,
    prefix: Int,
    total: Option[Biff12.Record]
  )
  private final case class Layout(
    header: Biff12.Record,
    columns: Biff12.Record,
    columnsEnd: Biff12.Record,
    entries: Vector[ColumnBlock],
    style: Biff12.Record,
    visible: Vector[Biff12.Record]
  )

  private def layout(path: String, b: Array[Byte]): XLResult[Layout] =
    Biff12
      .foldFrames(path, b, (List.empty[Int], Vector.empty[Biff12.Record])) {
        case ((skip, all), r) =>
          r.kind match
            case 35 | 37 => Right(((r.kind + 1) :: skip) -> all)
            case 36 | 38 =>
              skip match
                case end :: tail if r.kind == end => Right(tail -> all)
                case _ => Left(r.invalid("unexpected table extension end"))
            case _ => Right(skip -> (if skip.isEmpty then all :+ r else all))
      }
      .flatMap { (pending, frames) =>
        def req(id: Int) =
          frames.find(_.kind == id).toRight(XLError.ParseError(path, s"missing table record $id"))
        for
          _ <- Either.cond(
            pending.isEmpty,
            (),
            XLError.ParseError(path, "unterminated table extension")
          )
          h <- req(343); s <- req(345); e <- req(346); style <- req(513)
          grouped <- frames
            .filter(r => r.frameOffset > s.frameOffset && r.frameOffset < e.frameOffset)
            .foldM(
              (
                s.endOffset,
                Option.empty[(Long, Biff12.Record)],
                Option.empty[Biff12.Record],
                Vector.empty[ColumnBlock]
              )
            ) { case ((prefix, start, total, cols), r) =>
              r.kind match
                case 347 =>
                  r.int(0).map(id => (prefix, Some((id.toLong & 0xffffffffL, r)), None, cols))
                case 352 => Right((prefix, start, Some(r), cols))
                case 348 =>
                  start.toRight(r.invalid("missing table column start")).map { (id, head) =>
                    (r.endOffset, None, None, cols :+ ColumnBlock(id, head, r, prefix, total))
                  }
                case _ => Right((prefix, start, total, cols))
            }
          _ <- Either.cond(grouped._2.isEmpty, (), e.invalid("incomplete table column"))
        yield Layout(h, s, e, grouped._4, style, frames)
      }

  private def nextString(r: Biff12.Record, at: Int): XLResult[Int] = r.int(at).flatMap { n =>
    if n == -1 then Right(at + 4)
    else
      Either.cond(
        n >= 0 && n <= (r.payloadSize - at - 4) / 2,
        at + 4 + n * 2,
        r.invalid("truncated table string")
      )
  }
  private def string(value: Option[String]): Array[Byte] =
    Biff12Out.encode(p => value.fold(p.int(-1))(p.wideString))

  def patch(
    path: String,
    source: Array[Byte],
    before: TableSpec,
    after: TableSpec,
    id: Long,
    context: XlsbFormula.Context,
    steps: Vector[XlsbAxisStep] = Vector.empty,
    queryPlan: Option[XlsbQueryTableAxis.Plan] = None
  ): XLResult[Array[Byte]] =
    // A table-only resize does not tell us where its old sort keys went. An explicit
    // structural edit supplies the mapping, including the stable identity of each surviving column.
    val grid = steps.foldLeft(Option(before.range)) { (range, e) =>
      range.flatMap { r =>
        if e.rows then
          GridAxisShift
            .interval(r.rowStart.index0, r.rowEnd.index0, e.first, e.delta, Row.MaxIndex0)
            .map((a, b) =>
              CellRange(ARef.from0(r.colStart.index0, a), ARef.from0(r.colEnd.index0, b))
            )
        else
          GridAxisShift
            .interval(r.colStart.index0, r.colEnd.index0, e.first, e.delta, Column.MaxIndex0)
            .map((a, b) =>
              CellRange(ARef.from0(a, r.rowStart.index0), ARef.from0(b, r.rowEnd.index0))
            )
      }
    }
    val checked = steps.nonEmpty && grid.exists(r =>
      r.start == after.range.start && r.end == after.range.end
    ) &&
      before.columns.zipWithIndex.forall { (col, index) =>
        val dest = steps
          .filterNot(_.rows)
          .foldLeft(Option(before.range.colStart.index0 + index))((i, e) =>
            i.flatMap(GridAxisShift.point(_, e.first, e.delta, Column.MaxIndex0))
          )
        dest.forall(i => after.columns.lift(i - after.range.colStart.index0).exists(_.id == col.id))
      }
    val bytes =
      if !checked then Right(source)
      else
        steps.foldM(source)((b, e) =>
          XlsbAxisGeometry(
            path,
            b,
            XlsbFormulaGridEdit.Edit(
              "",
              if e.rows then XlsbFormulaGridEdit.Axis.Rows
              else XlsbFormulaGridEdit.Axis.Columns,
              e.first,
              e.delta
            ),
            table = true
          )
        )
    bytes
      .flatMap(patchMapped(path, _, before, after, id, context, checked, queryPlan.isDefined))
      .flatMap(b => queryPlan.fold[XLResult[Array[Byte]]](Right(b))(_.bind(path, b)))

  private def patchMapped(
    path: String,
    source: Array[Byte],
    before: TableSpec,
    after: TableSpec,
    id: Long,
    context: XlsbFormula.Context,
    checked: Boolean,
    queryPlanned: Boolean
  ): XLResult[Array[Byte]] =
    if before == after then Right(source)
    else
      for
        original <- layout(path, source)
        freshBytes <- XlsbTables.write(after, id, context)
        fresh <- layout(path, freshBytes)
        oldId <- original.header.int(20)
        _ <- Either.cond(
          (oldId.toLong & 0xffffffffL) == id,
          (),
          original.header.invalid("table identity mismatch")
        )
        tpe <- original.header.int(16)
        orderChanged = before.columns.map(_.id) != after.columns.map(_.id)
        shapeChanged = before.range != after.range || orderChanged
        // XML-mapped columns own their XPath records. A checked source edit retains those blocks
        // by column ID and creates unmapped fields for new columns. An external connection has
        // its own schema, so a change to its bound columns still needs a connection-aware edit.
        connection <- original.header.int(60)
        _ <- Either.cond(
          !shapeChanged || (tpe == 0 && (checked || !original.visible
            .exists(
              _.kind == 530
            ))) || (tpe == 2 && checked && (!orderChanged || connection == 0)) || (tpe == 3 && checked && queryPlanned),
          (),
          XLError.UnsupportedCapability(
            "resize source table",
            path,
            "a data connection or sort state depends on its previous dimensions"
          )
        )
        header <- headerPatch(original.header, fresh.header, before, after)
        cols <- columnPatches(path, source, original, before, after, freshBytes, fresh)
        filter <- filterChanges(path, source, original, before, after, fresh)
        style <-
          if before.style != after.style then
            nextString(original.style, 2).map(end =>
              Vector(
                frame(
                  original.style,
                  applyFields(
                    original.style.payloadBytes,
                    0,
                    Vector(Patch(2, end, fresh.style.payloadBytes.drop(2)))
                  )
                )
              )
            )
          else Right(Vector.empty)
        result <- render(path, source, header ++ cols ++ filter ++ style)
      yield result

  private def headerPatch(
    r: Biff12.Record,
    newHeader: Biff12.Record,
    b: TableSpec,
    a: TableSpec
  ): XLResult[Vector[Patch]] = for
    nameEnd <- nextString(r, 64)
    displayEnd <- nextString(r, nameEnd)
  yield
    val newBytes = newHeader.payloadBytes
    val old = r.payloadBytes
    val patches = Vector.newBuilder[Patch]
    def update(from: Int, n: Int): Unit = patches += Patch(
      r.payloadOffset + from,
      r.payloadOffset + from + n,
      Arrays.copyOfRange(newBytes, from, from + n)
    )
    if b.range != a.range then update(0, 16)
    if b.showHeaderRow != a.showHeaderRow then update(24, 4)
    if b.showTotalsRow != a.showTotalsRow then
      update(28, 4)
      if a.showTotalsRow then
        patches += Patch(r.payloadOffset + 32, r.payloadOffset + 33, Array((old(32) | 1).toByte))
    if b.name != a.name then
      patches += Patch(r.payloadOffset + 64, r.payloadOffset + nameEnd, string(Some(a.name)))
    if b.displayName != a.displayName then
      patches += Patch(
        r.payloadOffset + nameEnd,
        r.payloadOffset + displayEnd,
        string(Some(a.displayName))
      )
    val fields = patches.result()
    // Variable-length changes must regenerate the owning BIFF12 frame size.
    if fields.isEmpty then Vector.empty
    else Vector(frame(r, applyFields(old, r.payloadOffset, fields)))

  private def applyFields(payload: Array[Byte], start: Int, edits: Vector[Patch]): Array[Byte] =
    Biff12Out.encode { p =>
      val end = edits.sortBy(_.from).foldLeft(0) { (at, edit) =>
        p.bytes(Arrays.copyOfRange(payload, at, edit.from - start)); p.bytes(edit.bytes);
        edit.until - start
      }
      p.bytes(Arrays.copyOfRange(payload, end, payload.length))
    }

  private def columnPatches(
    path: String,
    bytes: Array[Byte],
    old: Layout,
    before: TableSpec,
    after: TableSpec,
    newBytes: Array[Byte],
    fresh: Layout
  ): XLResult[Vector[Patch]] =
    if before.columns == after.columns then Right(Vector.empty)
    else
      val oldColumns = before.columns.map(c => c.id -> c).toMap
      val byId = old.entries.map(c => c.id -> c).toMap
      after.columns
        .zip(fresh.entries)
        .traverse { (c, newBlock) =>
          byId.get(c.id) match
            case None =>
              Right(Arrays.copyOfRange(newBytes, newBlock.prefix, newBlock.end.endOffset))
            case Some(oldBlock) =>
              oldColumns
                .get(c.id)
                .toRight(oldBlock.start.invalid("column identity mismatch"))
                .flatMap { was =>
                  if was == c then
                    Right(Arrays.copyOfRange(bytes, oldBlock.prefix, oldBlock.end.endOffset))
                  else mergeColumn(bytes, oldBlock, was, c, newBlock)
                }
        }
        .map { all =>
          val head = old.columns.payloadBytes; le(head).putInt(0, after.columns.size)
          val end = old.entries.lastOption.fold(old.columns.endOffset)(_.end.endOffset)
          Vector(
            frame(old.columns, head),
            Patch(old.columns.endOffset, end, Biff12Out.encode(p => all.foreach(p.bytes)))
          )
        }

  private def mergeColumn(
    src: Array[Byte],
    old: ColumnBlock,
    was: TableColumn,
    now: TableColumn,
    fresh: ColumnBlock
  ): XLResult[Array[Byte]] =
    val r = old.start
    for caption <- nextString(r, 24); label <- nextString(r, caption); end <- nextString(r, label)
    yield
      val fields = Vector.newBuilder[Patch]
      val raw = r.payloadBytes
      if was.totalsRowFunction != now.totalsRowFunction then
        fields += Patch(4, 8, Arrays.copyOfRange(fresh.start.payloadBytes, 4, 8))
      if was.name != now.name then fields += Patch(caption, label, string(Some(now.name)))
      if was.totalsRowLabel != now.totalsRowLabel then
        fields += Patch(label, end, string(now.totalsRowLabel))
      Biff12Out.encode { p =>
        p.bytes(Arrays.copyOfRange(src, old.prefix, r.frameOffset))
        p.record(347, applyFields(raw, 0, fields.result()))
        if was.totalsRowFunction == now.totalsRowFunction then
          p.bytes(Arrays.copyOfRange(src, r.endOffset, old.end.endOffset))
        else
          // BrtListTrFmla follows the optional calculated-column formula, before mapping/extensions.
          val first = r.endOffset
          val insertion = old.total.map(_.frameOffset).getOrElse {
            val tail = Arrays.copyOfRange(src, first, old.end.frameOffset)
            if tail.isEmpty then first
            else
              Biff12
                .foldFrames("table column", tail, first) { (pos, frame) =>
                  Right(
                    if frame.frameOffset == 0 && frame.kind == 351 then first + frame.endOffset
                    else pos
                  )
                }
                .getOrElse(first)
          }
          p.bytes(Arrays.copyOfRange(src, first, insertion))
          fresh.total.foreach(f => p.record(f.kind, f.payloadBytes))
          p.bytes(
            Arrays.copyOfRange(src, old.total.fold(insertion)(_.endOffset), old.end.endOffset)
          )
      }

  private def filterChanges(
    path: String,
    bytes: Array[Byte],
    old: Layout,
    before: TableSpec,
    after: TableSpec,
    fresh: Layout
  ): XLResult[Vector[Patch]] =
    val from = old.visible.find(_.kind == 161); val to = fresh.visible.find(_.kind == 161)
    (from, to) match
      case (None, None) => Right(Vector.empty)
      case (None, Some(n)) =>
        Right(
          Vector(
            Patch(
              old.header.endOffset,
              old.header.endOffset,
              Biff12Out.encode(p => { p.record(161, n.payloadBytes); p.record(162) })
            )
          )
        )
      case (Some(r), None) =>
        old.visible
          .find(_.kind == 162)
          .toRight(r.invalid("missing table filter end"))
          .map(e => Vector(Patch(r.frameOffset, e.endOffset, Array.emptyByteArray)))
      case (Some(r), Some(n)) =>
        val positions = after.columns.zipWithIndex.map((c, i) => c.id -> i).toMap
        val children = old.visible.filter(_.kind == 163)
        children
          .traverse { c =>
            c.int(0).flatMap { i =>
              before.columns.lift(i).toRight(c.invalid("invalid source filter column")).flatMap {
                oldColumn =>
                  positions.get(oldColumn.id) match
                    case Some(j) =>
                      Right(
                        Option
                          .when(i != j)(
                            Patch(c.payloadOffset, c.payloadOffset + 4, Biff12Out.encode(_.int(j)))
                          )
                          .toList
                      )
                    case None =>
                      old.visible
                        .find(f => f.kind == 164 && f.frameOffset > c.frameOffset)
                        .toRight(c.invalid("missing filter column end"))
                        .map(e => List(Patch(c.frameOffset, e.endOffset, Array.emptyByteArray)))
              }
            }
          }
          .map { relocated =>
            val range =
              if !Arrays.equals(r.payloadBytes, n.payloadBytes) then
                Vector(frame(r, n.payloadBytes))
              else Vector.empty
            range ++ relocated.flatten
          }
